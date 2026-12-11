"""
Nested block editing module: find block references inside block definitions and move
them using the coordinate system of the parent block.

Why this exists
---------------
``move_object`` only sees entities that live directly in model/paper space. A block
reference nested inside another block definition (for example a "Door" inside an
"Apartment" block) is not reachable that way. This module walks the block table
(the ActiveX equivalent of ``vla-item`` on the block table), finds nested references by
EffectiveName (recursively) and moves them with ``Move`` (``vla-move``).

Coordinate handling
-------------------
Entities inside a definition are stored in that definition's local coordinates, and each
instance of the parent maps local -> parent/world through its own insertion point,
rotation, scale (negative = mirrored) and normal. "0.5 to the left" therefore means
different WCS vectors for different instances. The displacement is interpreted in one
of two frames:

``parent_local`` (default)
    The vector is in the coordinate system of the ``parent_block`` definition, i.e. the
    system you see when editing that block in the block editor. Every instance of the
    parent follows, each in its own rotated/mirrored/scaled way.

``world``
    The vector is in WCS as seen on one particular parent instance (``instance_handle``).
    It is converted into the definition's local coordinates with the inverse of that
    instance's rotation/scale/mirror/normal, so "left" on screen stays "left" on screen
    for that instance. Note the edit still changes the shared definition, so other
    instances of the parent change too (in their own local frame).

When the match sits deeper than ``parent_block`` (``recursive``), the vector is carried
down through the transforms of every intermediate nested reference.

IMPORTANT: block definitions are shared. Moving a nested reference changes every
instance of the parent block (and anything nested elsewhere that uses it).

Hooks used by server.py (same shape as cad_extensions.CADExtensions):

    nested = NestedBlockTools(controller, ensure_running, drawing_state)
    nested.tool_definitions()
    nested.handles_tool(name)
    nested.call_tool(name, arguments)
"""

import json
import logging
import math
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

import mcp.types as types
import pythoncom
import win32com.client

logger = logging.getLogger('nested_blocks')

FRAMES = ("parent_local", "world")
MAX_DEPTH = 32
EPS = 1e-9

Matrix = List[List[float]]
Vector = List[float]


# ---------------------------------------------------------------------------
# Pure transform math (no CAD access, unit-testable)
# ---------------------------------------------------------------------------

def identity() -> Matrix:
    return [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]]


def mat_mul(a: Matrix, b: Matrix) -> Matrix:
    return [[sum(a[i][k] * b[k][j] for k in range(3)) for j in range(3)] for i in range(3)]


def mat_vec(m: Matrix, v: Sequence[float]) -> Vector:
    return [sum(m[i][k] * v[k] for k in range(3)) for i in range(3)]


def mat_inverse(m: Matrix) -> Matrix:
    """Inverse of a 3x3 matrix (adjugate / determinant)."""
    (a, b, c), (d, e, f), (g, h, i) = m
    det = a * (e * i - f * h) - b * (d * i - f * g) + c * (d * h - e * g)
    if abs(det) < 1e-18:
        raise ValueError("Block reference transform is singular (a scale factor is zero)")
    inv_det = 1.0 / det
    return [
        [(e * i - f * h) * inv_det, (c * h - b * i) * inv_det, (b * f - c * e) * inv_det],
        [(f * g - d * i) * inv_det, (a * i - c * g) * inv_det, (c * d - a * f) * inv_det],
        [(d * h - e * g) * inv_det, (b * g - a * h) * inv_det, (a * e - b * d) * inv_det],
    ]


def _cross(u: Sequence[float], v: Sequence[float]) -> Vector:
    return [
        u[1] * v[2] - u[2] * v[1],
        u[2] * v[0] - u[0] * v[2],
        u[0] * v[1] - u[1] * v[0],
    ]


def _normalize(v: Sequence[float]) -> Vector:
    length = math.sqrt(sum(x * x for x in v))
    if length < 1e-12:
        raise ValueError("Zero-length vector")
    return [x / length for x in v]


def ocs_matrix(normal: Sequence[float]) -> Matrix:
    """OCS -> WCS rotation for an entity normal (AutoCAD arbitrary axis algorithm).

    Columns are the OCS X, Y and Z axes expressed in WCS.
    """
    n = _normalize(normal)
    if abs(n[0]) < 1.0 / 64.0 and abs(n[1]) < 1.0 / 64.0:
        ax = _normalize(_cross([0.0, 1.0, 0.0], n))
    else:
        ax = _normalize(_cross([0.0, 0.0, 1.0], n))
    ay = _normalize(_cross(n, ax))
    return [[ax[0], ay[0], n[0]], [ax[1], ay[1], n[1]], [ax[2], ay[2], n[2]]]


def reference_linear_part(
    rotation: float,
    scale: Sequence[float],
    normal: Sequence[float] = (0.0, 0.0, 1.0),
) -> Matrix:
    """Linear part (no translation) mapping block-local vectors to the container's frame.

    L = OCS(normal) * Rz(rotation) * diag(scale). Negative scale factors express mirroring.
    Translation, and the block base point, do not affect displacement vectors.
    """
    c, s = math.cos(rotation), math.sin(rotation)
    rz = [[c, -s, 0.0], [s, c, 0.0], [0.0, 0.0, 1.0]]
    sc = [[scale[0], 0.0, 0.0], [0.0, scale[1], 0.0], [0.0, 0.0, scale[2]]]
    return mat_mul(ocs_matrix(normal), mat_mul(rz, sc))


def local_displacement(
    displacement: Sequence[float],
    frame: str,
    instance_linear: Optional[Matrix],
    path_linear: Matrix,
) -> Vector:
    """Convert a user displacement into the coordinates of the definition holding the entity.

    Args:
        displacement: vector as supplied by the caller
        frame: "parent_local" or "world"
        instance_linear: linear part of the chosen parent instance (world frame only)
        path_linear: product of the linear parts of the nested references between the
            named parent definition and the definition that holds the entity
    """
    total = path_linear
    if frame == "world":
        if instance_linear is None:
            raise ValueError("The world frame needs an instance transform")
        total = mat_mul(instance_linear, path_linear)
    return mat_vec(mat_inverse(total), displacement)


# ---------------------------------------------------------------------------
# MCP tool schemas
# ---------------------------------------------------------------------------

def _tool_specs() -> List[Dict[str, Any]]:
    return [
        {
            "name": "list_block_contents",
            "description": (
                "List the block references stored inside a block definition (block table entry), "
                "optionally recursing into nested definitions. Reports handle, effective name, "
                "insertion point, rotation (radians), scale factors (negative = mirrored) and "
                "normal, so nested blocks can be located before moving them."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "block_name": {
                        "type": "string",
                        "description": "Block definition to open (effective/definition name, not an anonymous *U name)",
                    },
                    "recursive": {
                        "type": "boolean",
                        "description": "Also open nested block definitions (default true)",
                    },
                },
                "required": ["block_name"],
            },
        },
        {
            "name": "move_nested_block",
            "description": (
                "Move block references that are nested inside a block definition, found by EffectiveName "
                "(or by handle) and searched recursively. The displacement is converted into the local "
                "coordinates of the definition that holds the reference, honouring the rotation, scale, "
                "mirroring and normal of the parent. frame='parent_local' (default) reads the vector in the "
                "parent block's own coordinates (what you see in the block editor); frame='world' reads it in "
                "WCS as seen on the parent instance given by instance_handle, so 'left' on screen stays 'left' "
                "even if that instance is rotated/mirrored/scaled. WARNING: block definitions are shared, so "
                "every instance of the parent block changes. Use dry_run to preview computed vectors."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "parent_block": {
                        "type": "string",
                        "description": "Name of the block definition to open (e.g. the apartment block)",
                    },
                    "child_names": {
                        "type": "array",
                        "description": "Effective names of nested block references to move",
                        "items": {"type": "string"},
                        "minItems": 1,
                    },
                    "child_handles": {
                        "type": "array",
                        "description": "Handles of specific nested entities (from list_block_contents) to move",
                        "items": {"type": "string"},
                        "minItems": 1,
                    },
                    "displacement": {
                        "type": "array",
                        "description": "Displacement [dx, dy, dz] in the chosen frame; dz defaults to 0",
                        "items": {"type": "number"},
                        "minItems": 2,
                        "maxItems": 3,
                    },
                    "frame": {
                        "type": "string",
                        "enum": list(FRAMES),
                        "description": "parent_local (default): parent block coordinates. world: WCS as seen on instance_handle",
                    },
                    "instance_handle": {
                        "type": "string",
                        "description": "Handle of the parent block reference whose transform defines 'world'; required for frame=world",
                    },
                    "recursive": {
                        "type": "boolean",
                        "description": "Search nested definitions below parent_block too (default true)",
                    },
                    "dry_run": {
                        "type": "boolean",
                        "description": "Only compute and report the local vectors; move nothing (default false)",
                    },
                },
                "required": ["parent_block", "displacement"],
                "anyOf": [
                    {"required": ["child_names"]},
                    {"required": ["child_handles"]},
                ],
            },
        },
    ]


# ---------------------------------------------------------------------------
# Implementation
# ---------------------------------------------------------------------------

class NestedBlockTools:
    """Nested block inspection and transform-aware moves built on CADController."""

    def __init__(
        self,
        controller,
        ensure_running: Callable[[], bool],
        drawing_state: Optional[Dict[str, Any]] = None,
    ):
        self.controller = controller
        self.ensure_running = ensure_running
        self.drawing_state = drawing_state if drawing_state is not None else {}
        self._tool_names = {spec["name"] for spec in _tool_specs()}

    # ----- MCP integration ------------------------------------------------

    def tool_definitions(self) -> List[types.Tool]:
        return [types.Tool(**spec) for spec in _tool_specs()]

    def handles_tool(self, name: str) -> bool:
        return name in self._tool_names

    def call_tool(self, name: str, arguments: Optional[Dict[str, Any]]) -> str:
        arguments = arguments or {}
        if not self.controller.is_running() and not self.ensure_running():
            raise RuntimeError("Could not start or reach CAD")

        parent_block = arguments.get("parent_block") or arguments.get("block_name")
        if not isinstance(parent_block, str) or not parent_block.strip():
            raise ValueError("A block name is required")
        parent_block = parent_block.strip()
        recursive = arguments.get("recursive", True)

        if name == "list_block_contents":
            contents = self.list_block_contents(parent_block, bool(recursive))
            return json.dumps({"block": parent_block, "contents": contents})

        if name == "move_nested_block":
            result = self.move_nested_block(
                parent_block=parent_block,
                displacement=arguments.get("displacement"),
                child_names=arguments.get("child_names"),
                child_handles=arguments.get("child_handles"),
                frame=arguments.get("frame", "parent_local"),
                instance_handle=arguments.get("instance_handle"),
                recursive=bool(recursive),
                dry_run=bool(arguments.get("dry_run", False)),
            )
            self.drawing_state["last_command"] = (
                f"Move nested blocks in '{parent_block}' by {arguments.get('displacement')}"
            )
            self.drawing_state["last_result"] = "Success" if result.get("success") else "Failed"
            return json.dumps(result)

        raise ValueError(f"Unknown nested block tool: {name}")

    # ----- COM helpers ----------------------------------------------------

    @staticmethod
    def _is_block_reference(entity) -> bool:
        try:
            return "blockreference" in str(entity.ObjectName).casefold()
        except Exception:
            return False

    @staticmethod
    def _effective_name(entity) -> Optional[str]:
        try:
            name = str(entity.EffectiveName).strip()
            if name:
                return name
        except Exception:
            pass
        try:
            return str(entity.Name).strip() or None
        except Exception:
            return None

    @staticmethod
    def _definition_name(entity) -> Optional[str]:
        """Block table name that actually stores this reference's geometry."""
        try:
            return str(entity.Name).strip() or None
        except Exception:
            return None

    @staticmethod
    def _linear_part(entity) -> Matrix:
        normal = [float(x) for x in entity.Normal]
        scale = (
            float(entity.XScaleFactor),
            float(entity.YScaleFactor),
            float(entity.ZScaleFactor),
        )
        return reference_linear_part(float(entity.Rotation), scale, normal)

    def _get_definition(self, name: str):
        try:
            return self.controller.doc.Blocks.Item(name)
        except Exception:
            raise ValueError(f"Block definition '{name}' not found")

    def _walk(
        self,
        block_name: str,
        path_linear: Matrix,
        path: List[str],
        recursive: bool,
        stack: Tuple[str, ...] = (),
    ):
        """Yield (entity, holding_definition_name, path_linear, path) for every block
        reference found in the definition and, when recursive, in nested definitions."""
        if len(stack) >= MAX_DEPTH or block_name.casefold() in {s.casefold() for s in stack}:
            logger.warning(f"Stopped descending at '{block_name}' (cycle or depth limit)")
            return
        definition = self._get_definition(block_name)
        for entity in definition:
            if not self._is_block_reference(entity):
                continue
            yield entity, block_name, path_linear, path
            if recursive:
                child_def = self._definition_name(entity)
                if child_def:
                    child_linear = mat_mul(path_linear, self._linear_part(entity))
                    yield from self._walk(
                        child_def,
                        child_linear,
                        path + [self._effective_name(entity) or child_def],
                        recursive,
                        stack + (block_name,),
                    )

    # ----- operations -----------------------------------------------------

    def list_block_contents(self, block_name: str, recursive: bool = True) -> List[Dict[str, Any]]:
        """Return a flat list of nested block references with their path from block_name."""
        rows = []
        for entity, holder, _linear, path in self._walk(block_name, identity(), [block_name], recursive):
            rows.append({
                "handle": str(entity.Handle),
                "effective_name": self._effective_name(entity),
                "defined_in": holder,
                "path": path,
                "layer": str(entity.Layer),
                "insertion_point": [round(float(x), 6) for x in entity.InsertionPoint],
                "rotation": round(float(entity.Rotation), 9),
                "scale": [
                    round(float(entity.XScaleFactor), 9),
                    round(float(entity.YScaleFactor), 9),
                    round(float(entity.ZScaleFactor), 9),
                ],
                "normal": [round(float(x), 9) for x in entity.Normal],
            })
        return rows

    def move_nested_block(
        self,
        parent_block: str,
        displacement: Optional[Sequence[float]],
        child_names: Optional[List[str]] = None,
        child_handles: Optional[List[str]] = None,
        frame: str = "parent_local",
        instance_handle: Optional[str] = None,
        recursive: bool = True,
        dry_run: bool = False,
    ) -> Dict[str, Any]:
        if frame not in FRAMES:
            raise ValueError("frame must be parent_local or world")
        if not isinstance(displacement, (list, tuple)) or len(displacement) not in (2, 3):
            raise ValueError("Displacement must contain two or three coordinates")
        vector = [float(v) for v in displacement]
        if len(vector) == 2:
            vector.append(0.0)

        if not child_names and not child_handles:
            raise ValueError("Provide child_names or child_handles")
        for label, values in (("child_names", child_names), ("child_handles", child_handles)):
            if values is not None and (
                not isinstance(values, (list, tuple))
                or not values
                or any(not isinstance(v, str) or not v.strip() for v in values)
            ):
                raise ValueError(f"{label} must be a non-empty list of non-empty strings")
        wanted_names = {n.strip().casefold(): n.strip() for n in (child_names or [])}
        wanted_handles = {h.strip().upper() for h in (child_handles or [])}

        instance_linear = None
        if frame == "world":
            if not instance_handle:
                raise ValueError("frame=world requires instance_handle (a reference to the parent block)")
            instance = self.controller.doc.HandleToObject(instance_handle.strip())
            if not self._is_block_reference(instance):
                raise ValueError(f"{instance_handle} is not a block reference")
            instance_name = self._effective_name(instance)
            if not instance_name or instance_name.casefold() != parent_block.casefold():
                raise ValueError(
                    f"instance_handle refers to '{instance_name}', not to parent block '{parent_block}'"
                )
            instance_linear = self._linear_part(instance)

        # Collect (entity handle) -> list of (local vector, path, entity) over every route.
        found: Dict[str, Dict[str, Any]] = {}
        for entity, holder, path_linear, path in self._walk(
            parent_block, identity(), [parent_block], recursive
        ):
            handle = str(entity.Handle)
            name = self._effective_name(entity) or ""
            if name.casefold() not in wanted_names and handle.upper() not in wanted_handles:
                continue
            local = local_displacement(vector, frame, instance_linear, path_linear)
            record = found.setdefault(
                handle, {"entity": entity, "name": name, "holder": holder, "vectors": [], "paths": []}
            )
            record["vectors"].append(local)
            record["paths"].append(path)

        matched_names = {r["name"].casefold() for r in found.values()}
        matched_handles = {h.upper() for h in found}
        missing = [n for k, n in wanted_names.items() if k not in matched_names]
        missing += [h for h in sorted(wanted_handles) if h not in matched_handles]

        moves, skipped = [], []
        for handle, rec in found.items():
            first = rec["vectors"][0]
            if any(max(abs(a - b) for a, b in zip(first, other)) > 1e-7 for other in rec["vectors"][1:]):
                # The same shared entity is reached through differently transformed routes;
                # one Move cannot satisfy them all.
                skipped.append({
                    "handle": handle,
                    "name": rec["name"],
                    "reason": "reached through differently rotated/scaled routes; address it by "
                              "handle with a narrower parent_block",
                    "paths": rec["paths"],
                })
                continue
            moves.append((handle, rec, first))

        report = []
        moved = 0
        failed = []
        base = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [0.0, 0.0, 0.0])
        for handle, rec, local in moves:
            entry = {
                "handle": handle,
                "name": rec["name"],
                "defined_in": rec["holder"],
                "local_vector": [round(x, 9) for x in local],
                "path": rec["paths"][0],
            }
            if not dry_run:
                try:
                    target = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, local)
                    rec["entity"].Move(base, target)
                    moved += 1
                except Exception as e:
                    failed.append(handle)
                    entry["error"] = str(e)
                    logger.error(f"Could not move nested block {handle}: {e}")
            report.append(entry)

        if moved:
            self.controller.refresh_view()

        success = bool(moves) and not failed and not skipped and not missing
        return {
            "success": success,
            "dry_run": dry_run,
            "frame": frame,
            "matched": len(found),
            "moved": moved,
            "moves": report,
            "skipped": skipped,
            "failed_handles": failed,
            "missing": missing,
            "note": "Block definitions are shared: all instances of the parent block changed."
                    if moved else None,
        }
