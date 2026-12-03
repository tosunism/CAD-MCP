"""
Custom CAD extensions: filtered object selection, block filtering/renaming and move tool.

Everything added on top of the upstream CAD-MCP project lives in this module so that
the upstream files (server.py, cad_controller.py, nlp_processor.py) only need small,
generic hooks:

    extensions = CADExtensions(controller, ensure_running, drawing_state)
    extensions.tool_definitions()            -> extra MCP tools for list_tools
    extensions.handles_tool(name)            -> True if a tool belongs to this module
    extensions.call_tool(name, arguments)    -> JSON/text result for call_tool
    extensions.handles_command(type)         -> True for natural language command types
    extensions.run_command(parsed)           -> result dict for process_command
    parse_extension_command(command)         -> parsed dict or None (used by NLPProcessor)
"""

import json
import logging
import re
from typing import Any, Callable, Dict, List, Optional, Tuple, Union

import mcp.types as types
import pythoncom
import win32com.client

logger = logging.getLogger('cad_extensions')

VALID_SCOPES = ("model_space", "paper_space", "all_spaces")


# ---------------------------------------------------------------------------
# Natural language parsing (used by nlp_processor.NLPProcessor)
# ---------------------------------------------------------------------------

def parse_extension_command(command: str) -> Optional[Dict[str, Any]]:
    """Return a parsed command if the text is an extension command, otherwise None."""
    if "block" in command and any(k in command for k in ["rename", "change name"]):
        return parse_rename_blocks(command)
    return None


def parse_rename_blocks(command: str) -> Dict[str, Any]:
    """Extract parameters for renaming blocks"""
    prefix_match = re.search(r"prefix\s+(\w+)", command)
    prefix = prefix_match.group(1) if prefix_match else "Block"

    layer_match = re.search(r"layer\s+(\w+)", command)
    block_layer = layer_match.group(1) if layer_match else None

    name_prefix_match = re.search(r"block name prefix\s+(\w+)", command)
    name_prefix = name_prefix_match.group(1) if name_prefix_match else None

    return {
        "type": "rename_blocks",
        "prefix": prefix,
        "filter": {
            "layer": block_layer,
            "block_name_prefix": name_prefix,
        },
    }


# ---------------------------------------------------------------------------
# MCP tool schemas
# ---------------------------------------------------------------------------

def _transform_tool_spec(verb: str, past: str, description: str) -> Dict[str, Any]:
    """Schema shared by move_object and copy_object."""
    return {
        "name": f"{verb}_object",
        "description": description,
        "inputSchema": {
            "type": "object",
            "properties": {
                "handle": {
                    "type": "string",
                    "description": f"CAD handle of one object to {verb}; provide this or block_names",
                },
                "block_names": {
                    "type": "array",
                    "description": f"Effective block names to {verb}; every matching block reference in scope is {past}",
                    "items": {"type": "string"},
                    "minItems": 1,
                },
                "displacement": {
                    "type": "array",
                    "description": "Displacement vector [dx, dy, dz]; dz defaults to 0 when omitted",
                    "items": {"type": "number"},
                    "minItems": 2,
                    "maxItems": 3,
                },
                "scope": {
                    "type": "string",
                    "enum": list(VALID_SCOPES),
                    "description": "Spaces searched when block_names is used; paper_space includes all non-model layouts",
                },
            },
            "required": ["displacement"],
            "oneOf": [
                {"required": ["handle"]},
                {"required": ["block_names"]},
            ],
        },
    }


def _tool_specs() -> List[Dict[str, Any]]:
    return [
        _transform_tool_spec(
            "move", "moved",
            "Move one CAD object by handle or move all block references matching effective block names",
        ),
        _transform_tool_spec(
            "copy", "copied",
            "Copy one CAD object by handle or copy all block references matching effective block names; "
            "each copy is placed at the original position plus displacement and the new handles are returned",
        ),
        {
            "name": "list_objects",
            "description": "List objects in model space, paper space, or both; block references report their effective block name",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "object_type": {
                        "type": "string",
                        "description": "Optional COM object name, such as Circle or AcDbCircle",
                    },
                    "layer": {
                        "type": "string",
                        "description": "Optional layer name",
                    },
                    "block_name": {
                        "type": "string",
                        "description": "Optional exact block name filter; dynamic blocks use EffectiveName",
                    },
                    "scope": {
                        "type": "string",
                        "enum": list(VALID_SCOPES),
                        "description": "model_space (default) lists only model entities; paper_space lists all non-model layouts; all_spaces lists both. Block definition contents are never traversed.",
                    },
                },
            },
        },
        {
            "name": "rename_blocks",
            "description": "Rename blocks with a prefix, optionally filtered by layer or block name prefix",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "prefix": {"type": "string", "description": "Prefix for new block names"},
                    "filter": {
                        "type": "object",
                        "properties": {
                            "layer": {
                                "type": "string",
                                "description": "Only rename blocks containing entities on this layer",
                            },
                            "block_name_prefix": {
                                "type": "string",
                                "description": "Only rename blocks starting with this name prefix",
                            },
                        },
                    },
                },
                "required": ["prefix"],
            },
        },
    ]


# ---------------------------------------------------------------------------
# Extension implementation
# ---------------------------------------------------------------------------

class CADExtensions:
    """Filtered selection, block filtering/renaming and move tools built on CADController."""

    COMMAND_TYPES = ("rename_blocks",)

    def __init__(
        self,
        controller,
        ensure_running: Callable[[], bool],
        drawing_state: Optional[Dict[str, Any]] = None,
    ):
        """
        Args:
            controller: the CADController instance (provides doc, is_running, refresh_view)
            ensure_running: callable that starts CAD if needed and returns True when ready
            drawing_state: optional shared state dict updated with last_command/last_result
        """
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
        """Run an extension tool and return the text for the MCP response."""
        arguments = arguments or {}

        if name in ("move_object", "copy_object"):
            handle = arguments.get("handle")
            block_names = arguments.get("block_names")
            displacement = arguments.get("displacement")
            scope = arguments.get("scope", "model_space")
            if bool(handle) == bool(block_names):
                raise ValueError("Provide exactly one of handle or block_names")
            if not isinstance(displacement, (list, tuple)) or len(displacement) not in (2, 3):
                raise ValueError("Displacement must contain two or three coordinates")
            if scope not in VALID_SCOPES:
                raise ValueError("scope must be model_space, paper_space, or all_spaces")
            if block_names is not None and (
                not isinstance(block_names, (list, tuple))
                or not block_names
                or any(not isinstance(n, str) or not n.strip() for n in block_names)
            ):
                raise ValueError("block_names must be a non-empty list of non-empty strings")

            operation = self.move_object if name == "move_object" else self.copy_object
            result = operation(
                handle=handle, displacement=displacement, block_names=block_names, scope=scope
            )
            return json.dumps(result) if isinstance(result, dict) else str(result)

        if name == "list_objects":
            scope = arguments.get("scope", "model_space")
            if scope not in VALID_SCOPES:
                raise ValueError("scope must be model_space, paper_space, or all_spaces")
            objects = self.list_objects(
                object_type=arguments.get("object_type"),
                layer=arguments.get("layer"),
                block_name=arguments.get("block_name"),
                scope=scope,
            )
            if objects is None:
                raise RuntimeError("Could not read objects from the active CAD drawing")
            return json.dumps({"scope": scope, "count": len(objects), "objects": objects})

        if name == "rename_blocks":
            prefix = arguments.get("prefix")
            if not isinstance(prefix, str) or not prefix.strip():
                raise ValueError("prefix must be a non-empty string")
            block_filter = arguments.get("filter") or {}
            success = self.rename_blocks(
                prefix=prefix,
                filter_layer=block_filter.get("layer"),
                filter_block_name_prefix=block_filter.get("block_name_prefix"),
            )
            return json.dumps({"success": success})

        raise ValueError(f"Unknown extension tool: {name}")

    def handles_command(self, command_type: Optional[str]) -> bool:
        return command_type in self.COMMAND_TYPES

    def run_command(self, parsed_command: Dict[str, Any]) -> Dict[str, Any]:
        """Execute a command parsed by parse_extension_command (natural language path)."""
        if parsed_command.get("type") == "rename_blocks":
            prefix = parsed_command.get("prefix", "Block")
            block_filter = parsed_command.get("filter", {})
            success = self.rename_blocks(
                prefix=prefix,
                filter_layer=block_filter.get("layer"),
                filter_block_name_prefix=block_filter.get("block_name_prefix"),
            )
            return {
                "success": success,
                "message": f"Blocks renamed with prefix '{prefix}'",
            }
        return {"success": False, "message": "Unsupported extension command"}

    # ----- service-level operations (start CAD if needed, track state) ------

    def rename_block(self, old_name: str, new_name: str) -> bool:
        """Rename a single block definition."""
        if not self.controller.is_running() and not self.ensure_running():
            return False
        try:
            self.controller.doc.Blocks.Item(old_name).Name = new_name
            self.controller.refresh_view()
            success = True
        except Exception as e:
            logger.error(f"Error renaming block '{old_name}': {e}")
            success = False
        self.drawing_state["last_command"] = f"Rename block '{old_name}' to '{new_name}'"
        self.drawing_state["last_result"] = "Success" if success else "Failed"
        return success

    def move_object(
        self,
        handle: Optional[str] = None,
        displacement: Optional[Tuple[float, ...]] = None,
        block_names: Optional[List[str]] = None,
        scope: str = "model_space",
    ) -> Union[bool, Dict[str, Any]]:
        """Move an object by handle or move block references by effective name."""
        if not self.controller.is_running() and not self.ensure_running():
            return False

        result = self._move_object(handle, displacement, block_names=block_names, scope=scope)
        succeeded = result.get("success", False) if isinstance(result, dict) else result
        if block_names is not None:
            command = f"Move blocks {block_names} by {displacement} in {scope}"
        else:
            command = f"Move object {handle} by {displacement}"
        self.drawing_state["last_command"] = command
        self.drawing_state["last_result"] = "Success" if succeeded else "Failed"
        return result

    def copy_object(
        self,
        handle: Optional[str] = None,
        displacement: Optional[Tuple[float, ...]] = None,
        block_names: Optional[List[str]] = None,
        scope: str = "model_space",
    ) -> Union[bool, Dict[str, Any]]:
        """Copy an object by handle or copy block references by effective name."""
        if not self.controller.is_running() and not self.ensure_running():
            return False

        result = self._copy_object(handle, displacement, block_names=block_names, scope=scope)
        succeeded = result.get("success", False) if isinstance(result, dict) else result
        if block_names is not None:
            command = f"Copy blocks {block_names} by {displacement} in {scope}"
        else:
            command = f"Copy object {handle} by {displacement}"
        self.drawing_state["last_command"] = command
        self.drawing_state["last_result"] = "Success" if succeeded else "Failed"
        return result

    def list_objects(
        self,
        object_type: Optional[str] = None,
        layer: Optional[str] = None,
        block_name: Optional[str] = None,
        scope: str = "model_space",
    ) -> Optional[List[Dict[str, Any]]]:
        """List drawing-space objects, optionally filtered by type, layer, or block."""
        if not self.controller.is_running() and not self.ensure_running():
            return None
        return self._list_objects(object_type, layer, block_name, scope)

    def rename_blocks(self, prefix="Block", filter_layer=None, filter_block_name_prefix=None) -> bool:
        """Rename blocks by given prefix, with optional filters"""
        if not self.controller.is_running() and not self.ensure_running():
            return False
        try:
            doc = self.controller.doc
            count = 1

            for block in doc.Blocks:
                if block.IsLayout or block.Name.startswith("*"):
                    continue

                # Filter by block name prefix if specified
                if filter_block_name_prefix and not block.Name.startswith(filter_block_name_prefix):
                    continue

                # Filter by layer if specified (check all entities in block)
                if filter_layer:
                    has_layer = any(entity.Layer == filter_layer for entity in block)
                    if not has_layer:
                        continue

                new_name = f"{prefix}-{count}"
                doc.Blocks.Item(block.Name).Name = new_name
                count += 1

            self.controller.refresh_view()
            return True

        except Exception as e:
            logger.error(f"Error renaming blocks: {e}")
            return False

    # ----- CAD helpers ------------------------------------------------------

    def _space_entities(self, scope: str):
        """Yield entities from drawing spaces without traversing block definitions."""
        doc = self.controller.doc
        normalized_scope = str(scope or "model_space").strip().casefold()
        if normalized_scope not in set(VALID_SCOPES):
            raise ValueError("Scope must be model_space, paper_space, or all_spaces")

        if normalized_scope in {"model_space", "all_spaces"}:
            for entity in doc.ModelSpace:
                yield entity, "model_space", None

        if normalized_scope in {"paper_space", "all_spaces"}:
            # Iterate each non-model layout's block so paper-space entities in all
            # layouts are included. This visits layout contents, not block definitions.
            for layout in doc.Layouts:
                layout_name = str(layout.Name)
                if layout_name.casefold() == "model":
                    continue
                for entity in layout.Block:
                    yield entity, "paper_space", layout_name

    @staticmethod
    def _effective_block_name(entity, class_name: Optional[str] = None) -> Optional[str]:
        """Return a block reference's user-facing name, including dynamic blocks."""
        class_name = class_name or str(entity.ObjectName)
        normalized_name = class_name.casefold()
        if "blockreference" not in normalized_name and not normalized_name.endswith("minsertblock"):
            return None

        try:
            effective_name = str(entity.EffectiveName).strip()
            if effective_name:
                return effective_name
        except Exception:
            # Some CAD-compatible applications do not expose EffectiveName.
            pass

        try:
            name = str(entity.Name).strip()
            return name or None
        except Exception:
            return None

    @staticmethod
    def _movement_points(displacement: Tuple[float, ...]):
        if not isinstance(displacement, (list, tuple)) or len(displacement) not in (2, 3):
            raise ValueError("Displacement must contain two or three coordinates")

        vector = [float(value) for value in displacement]
        if len(vector) == 2:
            vector.append(0.0)

        base_point = win32com.client.VARIANT(
            pythoncom.VT_ARRAY | pythoncom.VT_R8,
            [0.0, 0.0, 0.0],
        )
        target_point = win32com.client.VARIANT(
            pythoncom.VT_ARRAY | pythoncom.VT_R8,
            vector,
        )
        return vector, base_point, target_point

    def _move_object(
        self,
        handle: Optional[str],
        displacement: Optional[Tuple[float, ...]],
        block_names: Optional[List[str]] = None,
        scope: str = "model_space",
    ) -> Union[bool, Dict[str, Any]]:
        try:
            vector, base_point, target_point = self._movement_points(displacement)

            if block_names is None:
                if not isinstance(handle, str) or not handle.strip():
                    raise ValueError("A non-empty object handle is required")
                entity = self.controller.doc.HandleToObject(handle.strip())
                entity.Move(base_point, target_point)
                self.controller.refresh_view()
                logger.info(f"Moved CAD object {handle} by {vector}")
                return True

            if handle:
                raise ValueError("Provide either handle or block_names, not both")
            matches, missing_names = self._match_block_references(block_names, scope)

            moved = 0
            failed_handles = []
            for entity, _effective_name in matches:
                try:
                    entity.Move(base_point, target_point)
                    moved += 1
                except Exception as move_error:
                    try:
                        failed_handles.append(str(entity.Handle))
                    except Exception:
                        failed_handles.append("unknown")
                    logger.error(f"Could not move block reference: {move_error}")

            if moved:
                self.controller.refresh_view()

            result = {
                "success": bool(matches) and moved == len(matches) and not missing_names,
                "matched": len(matches),
                "moved": moved,
                "failed_handles": failed_handles,
                "missing_block_names": missing_names,
                "scope": str(scope or "model_space").strip().casefold(),
            }
            logger.info(f"Moved {moved} of {len(matches)} matching block references by {vector}")
            return result
        except Exception as e:
            logger.error(f"Error moving CAD object(s): {str(e)}")
            return False

    def _match_block_references(self, block_names: List[str], scope: str):
        """Return ([(entity, effective_name)], missing_names) for block references in scope."""
        if not isinstance(block_names, (list, tuple)) or not block_names:
            raise ValueError("block_names must be a non-empty list of names")
        requested_names = []
        for name in block_names:
            if not isinstance(name, str) or not name.strip():
                raise ValueError("Each block name must be a non-empty string")
            requested_names.append(name.strip())

        requested_by_key = {name.casefold(): name for name in requested_names}
        matches = []
        for entity, _space, _layout in self._space_entities(scope):
            effective_name = self._effective_block_name(entity)
            if effective_name and effective_name.casefold() in requested_by_key:
                matches.append((entity, effective_name))

        matched_names = {name.casefold() for _entity, name in matches}
        missing_names = [
            name for key, name in requested_by_key.items()
            if key not in matched_names
        ]
        return matches, missing_names

    @staticmethod
    def _copy_entity(entity, base_point, target_point) -> str:
        """Copy an entity, move the copy by the displacement and return its handle."""
        copied = entity.Copy()
        try:
            copied.Move(base_point, target_point)
        except Exception:
            # Do not leave a stray copy on top of the original.
            try:
                copied.Delete()
            except Exception:
                pass
            raise
        return str(copied.Handle)

    def _copy_object(
        self,
        handle: Optional[str],
        displacement: Optional[Tuple[float, ...]],
        block_names: Optional[List[str]] = None,
        scope: str = "model_space",
    ) -> Union[bool, Dict[str, Any]]:
        try:
            vector, base_point, target_point = self._movement_points(displacement)

            if block_names is None:
                if not isinstance(handle, str) or not handle.strip():
                    raise ValueError("A non-empty object handle is required")
                entity = self.controller.doc.HandleToObject(handle.strip())
                new_handle = self._copy_entity(entity, base_point, target_point)
                self.controller.refresh_view()
                logger.info(f"Copied CAD object {handle} by {vector} as {new_handle}")
                return {"success": True, "source_handle": handle.strip(), "new_handle": new_handle}

            if handle:
                raise ValueError("Provide either handle or block_names, not both")
            matches, missing_names = self._match_block_references(block_names, scope)

            new_handles = []
            failed_handles = []
            for entity, _effective_name in matches:
                try:
                    new_handles.append(self._copy_entity(entity, base_point, target_point))
                except Exception as copy_error:
                    try:
                        failed_handles.append(str(entity.Handle))
                    except Exception:
                        failed_handles.append("unknown")
                    logger.error(f"Could not copy block reference: {copy_error}")

            if new_handles:
                self.controller.refresh_view()

            result = {
                "success": bool(matches) and len(new_handles) == len(matches) and not missing_names,
                "matched": len(matches),
                "copied": len(new_handles),
                "new_handles": new_handles,
                "failed_handles": failed_handles,
                "missing_block_names": missing_names,
                "scope": str(scope or "model_space").strip().casefold(),
            }
            logger.info(f"Copied {len(new_handles)} of {len(matches)} matching block references by {vector}")
            return result
        except Exception as e:
            logger.error(f"Error copying CAD object(s): {str(e)}")
            return False

    def _list_objects(
        self,
        object_type: Optional[str],
        layer: Optional[str],
        block_name: Optional[str],
        scope: str,
    ) -> Optional[List[Dict[str, Any]]]:
        def normalize_type(value: str) -> str:
            value = str(value).strip().casefold()
            if value.startswith("acdb"):
                value = value[4:]
            return value.replace("_", "").replace(" ", "")

        try:
            normalized_type = normalize_type(object_type) if object_type else None
            normalized_layer = layer.casefold() if layer else None
            normalized_block_name = block_name.strip().casefold() if block_name else None
            objects = []

            for entity, space_name, layout_name in self._space_entities(scope):
                class_name = str(entity.ObjectName)
                entity_layer = str(entity.Layer)
                effective_block_name = self._effective_block_name(entity, class_name)
                if normalized_type and normalize_type(class_name) != normalized_type:
                    continue
                if normalized_layer and entity_layer.casefold() != normalized_layer:
                    continue
                if normalized_block_name and (
                    not effective_block_name
                    or effective_block_name.casefold() != normalized_block_name
                ):
                    continue

                objects.append({
                    "handle": str(entity.Handle),
                    "object_name": class_name,
                    "layer": entity_layer,
                    "block_name": effective_block_name,
                    "space": space_name,
                    "layout": layout_name,
                })

            return objects
        except Exception as e:
            logger.error(f"Error listing CAD objects: {str(e)}")
            return None
