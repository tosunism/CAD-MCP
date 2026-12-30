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
            "name": "list_block_entities",
            "description": (
                "List all entities inside a block definition with their local-space geometry, "
                "including lines, polylines (with vertices and bulges), arcs (angles in radians), "
                "circles, ellipses, hatches (pattern, area, bounding box, and boundary loops when "
                "associative/readable), splines, text, points, solids/faces, dimensions, and nested "
                "block references."
            ),
            "inputSchema": {
                "type": "object",
                "properties": {
                    "block_name": {
                        "type": "string",
                        "description": "Name of the block definition to inspect",
                    },
                    "recursive": {
                        "type": "boolean",
                        "description": "Also descend into nested block definitions (default false)",
                    },
                    "object_type": {
                        "type": "string",
                        "description": "Optional COM object name filter (e.g. Line, AcDbLine, Polyline, Arc, Hatch). 'Polyline' matches lightweight, 2D, and 3D polylines.",
                    },
                    "layer": {
                        "type": "string",
                        "description": "Optional exact layer name filter (case-insensitive)",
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
        if name == "list_block_contents":
            recursive = arguments.get("recursive", True)
            contents = self.list_block_contents(parent_block, bool(recursive))
            return json.dumps({"block": parent_block, "contents": contents})

        if name == "list_block_entities":
            recursive = arguments.get("recursive", False)
            if not isinstance(recursive, bool):
                raise ValueError("recursive must be a boolean")
            object_type = arguments.get("object_type")
            if object_type is not None and not isinstance(object_type, str):
                raise ValueError("object_type must be a string")
            layer = arguments.get("layer")
            if layer is not None and not isinstance(layer, str):
                raise ValueError("layer must be a string")
            entities = self.list_block_entities(
                block_name=parent_block,
                recursive=recursive,
                object_type=object_type,
                layer=layer,
            )
            return json.dumps({
                "block": parent_block,
                "recursive": recursive,
                "count": len(entities),
                "entities": entities,
            })

        if name == "move_nested_block":
            recursive = arguments.get("recursive", True)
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
            target = name.casefold()
            for block in self.controller.doc.Blocks:
                try:
                    if str(block.Name).casefold() == target:
                        return block
                except Exception:
                    continue
        raise ValueError(f"Block definition '{name}' not found")

    @staticmethod
    def _normalize_object_type(value: str) -> str:
        """Normalize COM object names for case- and prefix-insensitive filtering."""
        normalized = str(value).strip().casefold()
        if normalized.startswith("acdb"):
            normalized = normalized[4:]
        return normalized.replace("_", "").replace(" ", "")

    @staticmethod
    def _round_float(value: Any, digits: int = 6) -> float:
        return round(float(value), digits)

    @classmethod
    def _round_vector(cls, values: Any, digits: int = 6) -> List[float]:
        return [cls._round_float(v, digits) for v in values]

    @staticmethod
    def _chunk_points(
        flat_coords: Any, stride: int, z_value: Optional[float] = None, digits: int = 6
    ) -> List[List[float]]:
        """Group a flat COM coordinate array into [x, y, z] points."""
        coords = [float(v) for v in flat_coords]
        points: List[List[float]] = []
        for idx in range(0, len(coords) - stride + 1, stride):
            x = round(coords[idx], digits)
            y = round(coords[idx + 1], digits)
            z = round(coords[idx + 2], digits) if stride >= 3 else round(float(z_value or 0.0), digits)
            points.append([x, y, z])
        return points

    @staticmethod
    def _is_default_normal(normal: Any) -> bool:
        try:
            nx, ny, nz = (float(normal[0]), float(normal[1]), float(normal[2]))
            return abs(nx) < EPS and abs(ny) < EPS and abs(nz - 1.0) < EPS
        except Exception:
            return True

    @classmethod
    def _get_bounding_box(cls, entity: Any) -> Optional[Dict[str, List[float]]]:
        try:
            min_pt, max_pt = entity.GetBoundingBox()
            return {
                "min": cls._round_vector(min_pt),
                "max": cls._round_vector(max_pt),
            }
        except Exception:
            return None

    def _extract_entity_geometry(
        self, entity: Any, class_name: str, _include_loops: bool = True
    ) -> Dict[str, Any]:
        """Extract geometry dictionary from a CAD COM entity."""
        normalized = self._normalize_object_type(class_name)

        def safe_get(target: Dict[str, Any], key: str, getter, transform=None) -> None:
            try:
                value = getter()
                target[key] = transform(value) if transform is not None else value
            except Exception:
                pass

        def add_non_default_normal(target: Dict[str, Any]) -> None:
            try:
                normal = entity.Normal
                if not self._is_default_normal(normal):
                    target["normal"] = self._round_vector(normal, 9)
            except Exception:
                pass

        if normalized == "line":
            geom: Dict[str, Any] = {"type": "line"}
            safe_get(geom, "start_point", lambda: entity.StartPoint, self._round_vector)
            safe_get(geom, "end_point", lambda: entity.EndPoint, self._round_vector)
            safe_get(geom, "length", lambda: entity.Length, self._round_float)
            return geom

        if normalized in ("polyline", "lwpolyline"):
            geom = {"type": "polyline"}
            elevation = 0.0
            try:
                elevation = float(entity.Elevation)
            except Exception:
                pass
            geom["elevation"] = self._round_float(elevation)
            try:
                vertices = self._chunk_points(entity.Coordinates, 2, z_value=elevation)
                geom["vertices"] = vertices
                bulges = []
                for idx in range(len(vertices)):
                    try:
                        bulges.append(self._round_float(entity.GetBulge(idx), 9))
                    except Exception:
                        bulges.append(0.0)
                if any(abs(b) > EPS for b in bulges):
                    geom["bulges"] = bulges
            except Exception as e:
                geom["geometry_error"] = str(e)
            safe_get(geom, "closed", lambda: bool(entity.Closed))
            try:
                width = float(entity.ConstantWidth)
                if abs(width) > EPS:
                    geom["constant_width"] = self._round_float(width)
            except Exception:
                pass
            safe_get(geom, "length", lambda: entity.Length, self._round_float)
            safe_get(geom, "area", lambda: entity.Area, self._round_float)
            add_non_default_normal(geom)
            return geom

        if normalized == "2dpolyline":
            geom = {"type": "2d_polyline"}
            safe_get(geom, "elevation", lambda: entity.Elevation, self._round_float)
            try:
                vertices = self._chunk_points(entity.Coordinates, 3)
                geom["vertices"] = vertices
                bulges = []
                for idx in range(len(vertices)):
                    try:
                        bulges.append(self._round_float(entity.GetBulge(idx), 9))
                    except Exception:
                        bulges.append(0.0)
                if any(abs(b) > EPS for b in bulges):
                    geom["bulges"] = bulges
            except Exception as e:
                geom["geometry_error"] = str(e)
            safe_get(geom, "closed", lambda: bool(entity.Closed))
            safe_get(geom, "length", lambda: entity.Length, self._round_float)
            safe_get(geom, "area", lambda: entity.Area, self._round_float)
            add_non_default_normal(geom)
            return geom

        if normalized == "3dpolyline":
            geom = {"type": "3d_polyline"}
            try:
                geom["vertices"] = self._chunk_points(entity.Coordinates, 3)
            except Exception as e:
                geom["geometry_error"] = str(e)
            safe_get(geom, "closed", lambda: bool(entity.Closed))
            safe_get(geom, "length", lambda: entity.Length, self._round_float)
            return geom

        if normalized == "arc":
            geom = {"type": "arc"}
            safe_get(geom, "center", lambda: entity.Center, self._round_vector)
            safe_get(geom, "radius", lambda: entity.Radius, self._round_float)
            safe_get(geom, "start_angle", lambda: entity.StartAngle, lambda v: self._round_float(v, 9))
            safe_get(geom, "end_angle", lambda: entity.EndAngle, lambda v: self._round_float(v, 9))
            safe_get(geom, "total_angle", lambda: entity.TotalAngle, lambda v: self._round_float(v, 9))
            safe_get(geom, "start_point", lambda: entity.StartPoint, self._round_vector)
            safe_get(geom, "end_point", lambda: entity.EndPoint, self._round_vector)
            safe_get(geom, "arc_length", lambda: entity.ArcLength, self._round_float)
            add_non_default_normal(geom)
            return geom

        if normalized == "circle":
            geom = {"type": "circle"}
            safe_get(geom, "center", lambda: entity.Center, self._round_vector)
            safe_get(geom, "radius", lambda: entity.Radius, self._round_float)
            safe_get(geom, "circumference", lambda: entity.Circumference, self._round_float)
            safe_get(geom, "area", lambda: entity.Area, self._round_float)
            add_non_default_normal(geom)
            return geom

        if normalized == "ellipse":
            geom = {"type": "ellipse"}
            safe_get(geom, "center", lambda: entity.Center, self._round_vector)
            safe_get(geom, "major_axis", lambda: entity.MajorAxis, self._round_vector)
            safe_get(geom, "minor_axis", lambda: entity.MinorAxis, self._round_vector)
            safe_get(geom, "major_radius", lambda: entity.MajorRadius, self._round_float)
            safe_get(geom, "minor_radius", lambda: entity.MinorRadius, self._round_float)
            safe_get(geom, "radius_ratio", lambda: entity.RadiusRatio, lambda v: self._round_float(v, 9))
            safe_get(geom, "start_angle", lambda: entity.StartAngle, lambda v: self._round_float(v, 9))
            safe_get(geom, "end_angle", lambda: entity.EndAngle, lambda v: self._round_float(v, 9))
            add_non_default_normal(geom)
            return geom

        if normalized == "hatch":
            geom = {"type": "hatch"}
            safe_get(geom, "pattern_name", lambda: str(entity.PatternName))
            safe_get(geom, "pattern_scale", lambda: entity.PatternScale, self._round_float)
            safe_get(geom, "pattern_angle", lambda: entity.PatternAngle, lambda v: self._round_float(v, 9))
            safe_get(geom, "associative", lambda: bool(entity.AssociativeHatch))
            safe_get(geom, "elevation", lambda: entity.Elevation, self._round_float)
            safe_get(geom, "area", lambda: entity.Area, self._round_float)
            loop_count = None
            try:
                loop_count = int(entity.NumberOfLoops)
                geom["number_of_loops"] = loop_count
            except Exception:
                pass
            bbox = self._get_bounding_box(entity)
            if bbox is not None:
                geom["bounding_box"] = bbox
            if _include_loops and loop_count:
                loops = []
                for loop_idx in range(loop_count):
                    try:
                        loop_objs = entity.GetLoopAt(loop_idx)
                    except Exception:
                        break
                    if not loop_objs:
                        continue
                    if not isinstance(loop_objs, (list, tuple)):
                        loop_objs = (loop_objs,)
                    loop_entries = []
                    for loop_entity in loop_objs:
                        try:
                            loop_class = str(loop_entity.ObjectName)
                            loop_entry: Dict[str, Any] = {"object_name": loop_class}
                            try:
                                loop_entry["handle"] = str(loop_entity.Handle)
                            except Exception:
                                pass
                            loop_entry["geometry"] = self._extract_entity_geometry(
                                loop_entity, loop_class, _include_loops=False
                            )
                            loop_entries.append(loop_entry)
                        except Exception:
                            continue
                    if loop_entries:
                        loops.append(loop_entries)
                if loops:
                    geom["loops"] = loops
            add_non_default_normal(geom)
            return geom

        if normalized == "spline":
            geom = {"type": "spline"}
            safe_get(geom, "degree", lambda: int(entity.Degree))
            safe_get(geom, "closed", lambda: bool(entity.Closed))
            try:
                ctrl_pts = self._chunk_points(entity.ControlPoints, 3)
                if ctrl_pts:
                    geom["control_points"] = ctrl_pts
            except Exception:
                pass
            try:
                fit_pts = self._chunk_points(entity.FitPoints, 3)
                if fit_pts:
                    geom["fit_points"] = fit_pts
            except Exception:
                pass
            return geom

        if normalized in ("text", "mtext"):
            geom = {"type": normalized}
            safe_get(geom, "text", lambda: str(entity.TextString))
            safe_get(geom, "insertion_point", lambda: entity.InsertionPoint, self._round_vector)
            safe_get(geom, "height", lambda: entity.Height, self._round_float)
            safe_get(geom, "rotation", lambda: entity.Rotation, lambda v: self._round_float(v, 9))
            if normalized == "mtext":
                safe_get(geom, "width", lambda: entity.Width, self._round_float)
            add_non_default_normal(geom)
            return geom

        if normalized == "point":
            geom = {"type": "point"}
            safe_get(geom, "coordinates", lambda: entity.Coordinates, self._round_vector)
            return geom

        if normalized in ("solid", "trace", "face", "3dface"):
            geom = {"type": normalized}
            try:
                geom["vertices"] = self._chunk_points(entity.Coordinates, 3)
            except Exception as e:
                geom["geometry_error"] = str(e)
            return geom

        if "blockreference" in normalized or normalized.endswith("minsertblock"):
            geom = {"type": "block_reference"}
            geom["effective_name"] = self._effective_name(entity)
            safe_get(geom, "name", lambda: self._definition_name(entity))
            safe_get(geom, "insertion_point", lambda: entity.InsertionPoint, self._round_vector)
            safe_get(geom, "rotation", lambda: entity.Rotation, lambda v: self._round_float(v, 9))
            try:
                geom["scale"] = [
                    self._round_float(entity.XScaleFactor, 9),
                    self._round_float(entity.YScaleFactor, 9),
                    self._round_float(entity.ZScaleFactor, 9),
                ]
            except Exception:
                pass
            safe_get(geom, "normal", lambda: entity.Normal, lambda v: self._round_vector(v, 9))
            return geom

        if "dimension" in normalized:
            geom = {"type": normalized}
            safe_get(geom, "measurement", lambda: entity.Measurement, self._round_float)
            try:
                override = str(entity.TextOverride)
                if override:
                    geom["text_override"] = override
            except Exception:
                pass
            safe_get(geom, "text_position", lambda: entity.TextPosition, self._round_vector)
            bbox = self._get_bounding_box(entity)
            if bbox is not None:
                geom["bounding_box"] = bbox
            return geom

        geom = {"type": normalized}
        bbox = self._get_bounding_box(entity)
        if bbox is not None:
            geom["bounding_box"] = bbox
        return geom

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

    def list_block_entities(
        self,
        block_name: str,
        recursive: bool = False,
        object_type: Optional[str] = None,
        layer: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        """Return all entities inside a block definition along with their local geometry."""
        if not isinstance(block_name, str) or not block_name.strip():
            raise ValueError("A non-empty block_name is required")
        block_name = block_name.strip()

        normalized_type = self._normalize_object_type(object_type) if object_type else None
        normalized_layer = layer.strip().casefold() if layer else None
        polyline_types = {"polyline", "lwpolyline", "2dpolyline", "3dpolyline"}

        root_definition = self._get_definition(block_name)
        root_name = str(root_definition.Name)
        results: List[Dict[str, Any]] = []

        def matches_type(class_name: str) -> bool:
            if not normalized_type:
                return True
            entity_type = self._normalize_object_type(class_name)
            if normalized_type == "polyline":
                return entity_type in polyline_types
            return entity_type == normalized_type

        def walk(current_definition, current_name: str, path: List[str], stack: Tuple[str, ...]) -> None:
            for entity in current_definition:
                try:
                    class_name = str(entity.ObjectName)
                    entity_layer = str(entity.Layer)
                    handle = str(entity.Handle)
                except Exception as entity_err:
                    logger.warning(f"Skipping unreadable entity in block '{current_name}': {entity_err}")
                    continue

                if matches_type(class_name) and (
                    not normalized_layer or entity_layer.casefold() == normalized_layer
                ):
                    try:
                        geometry = self._extract_entity_geometry(entity, class_name)
                    except Exception as geom_err:
                        geometry = {
                            "type": self._normalize_object_type(class_name),
                            "geometry_error": str(geom_err),
                        }
                    record: Dict[str, Any] = {
                        "handle": handle,
                        "object_name": class_name,
                        "layer": entity_layer,
                        "defined_in": current_name,
                        "path": path,
                        "geometry": geometry,
                    }
                    if geometry.get("type") == "block_reference":
                        record["block_name"] = geometry.get("effective_name")
                    results.append(record)

                if recursive:
                    norm_class = self._normalize_object_type(class_name)
                    if "blockreference" in norm_class or norm_class.endswith("minsertblock"):
                        child_def_name = self._definition_name(entity)
                        if not child_def_name:
                            continue
                        next_stack = stack + (current_name,)
                        if len(next_stack) >= MAX_DEPTH or child_def_name.casefold() in {
                            s.casefold() for s in next_stack
                        }:
                            logger.warning(
                                f"Stopped descending at '{child_def_name}' (cycle or depth limit)"
                            )
                            continue
                        try:
                            child_definition = self._get_definition(child_def_name)
                            child_actual_name = str(child_definition.Name)
                        except Exception as lookup_err:
                            logger.warning(f"Skipping nested block '{child_def_name}': {lookup_err}")
                            continue
                        label = self._effective_name(entity) or child_actual_name
                        walk(child_definition, child_actual_name, path + [label], next_stack)

        walk(root_definition, root_name, [root_name], ())
        return results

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
