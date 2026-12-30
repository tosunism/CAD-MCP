# CAD-MCP Server (CAD Model Control Protocol Server)

[English](/README_en.md) | [English version](/README_zh.md)

## Project Introduction

CAD-MCP is an innovative CAD control service that allows controlling CAD software for drawing operations through natural language instructions. This project combines natural language processing and CAD automation technology, enabling users to create and modify CAD drawings through simple text commands without manually operating the CAD interface.

## Features

### CAD Control Functions

- **Multiple CAD Software Support**: Supports mainstream CAD software including AutoCAD, GstarCAD (GCAD) and ZWCAD
- **Basic Drawing Functions**:
  - Line drawing
  - Circle drawing
  - Arc drawing
  - Rectangle drawing
  - Polyline drawing
  - Text addition
  - Pattern filling
  - Dimension annotation
- **Object Editing**: Move an object by handle or move block references in batches by effective block name
- **Object Listing**: List model-space or paper-space objects with optional type, layer, or effective block-name filters
- **Layer Management**: Create and switch layers
- **Drawing Save**: Save the current drawing as a DWG file

### Natural Language Processing Functions

- **Command Parsing**: Parse natural language instructions into CAD operation parameters
- **Color Recognition**: Extract color information from text and apply it to drawing objects
- **Shape Keyword Mapping**: Support recognition of various shape description words
- **Action Keyword Mapping**: Recognize various drawing and editing actions

## Demo

The following is the demo video.

![Demo](imgs/demo.gif)

## Installation Requirements

### Dependencies

```
pywin32>=228    # Windows COM interface support
mcp>=0.1.0      # Model Control Protocol library
pydantic>=2.0.0 # Data validation
typing>=3.7.4.3 # Type annotation support
```

### System Requirements

- Windows operating system
- Installed CAD software (AutoCAD, GstarCAD, or ZWCAD)

## Configuration

The configuration file is located at `src/config.json` and contains the following main settings:

```json
{
    "server": {
        "name": "CAD MCP Server",
        "version": "1.0.0"
    },
    "cad": {
        "type": "AutoCAD",  
        "startup_wait_time": 20,
        "command_delay": 0.5
    },
    "output": {
        "directory": "./output",
        "default_filename": "cad_drawing.dwg"
    }
}
```

- **server**: Server name and version information
- **cad**: 
  - `type`: CAD software type (AutoCAD, GCAD, GstarCAD, or ZWCAD)
  - `startup_wait_time`: CAD startup waiting time (seconds)
  - `command_delay`: Command execution delay (seconds)
- **output**: Output file settings

## Usage

### Starting the Service

```
python src/server.py
```

### Claude Desktop & Windsurf

```bash
# add to claude_desktop_config.json. Note: use your path  
{
    "mcpServers": {
        "CAD": {
            "command": "python",
            "args": [
                # your path, e.g.: "C:\\cad-mcp\\src\\server.py"
                "~/server.py"
            ]
        }
    }
}
```

### Cursor

```bash
# Add according to the following diagram Cursor MCP. Note: use your path  
```
![Cursor config](imgs/cursor_config.png)

Note: Newer versions of Cursor also use JSON configuration; see the previous section.

### MCP Inspector

```bash
# Note: use your path  
npx -y @modelcontextprotocol/inspector python C:\\cad-mcp\\src\\server.py
```

### Service API

The server provides the following main API functions:

- `draw_line`: Draw a line
- `draw_circle`: Draw a circle
- `draw_arc`: Draw an arc
- `draw_polyline`: Draw a polyline
- `draw_rectangle`: Draw a rectangle
- `draw_text`: Add text
- `draw_hatch`: Draw a hatch pattern
- `add_dimension`: Add linear dimension
- `move_object`: Move by CAD handle or move block references matching `block_names`; batch moves default to model space and accept `scope` values `model_space`, `paper_space`, or `all_spaces`
- `copy_object`: Same arguments as `move_object`; copies the object(s) offset by `displacement` and returns the new handles
- `list_objects`: List object handles, COM object names, layers, effective `block_name`, space, and layout; `scope` defaults to `model_space` and can be `paper_space` or `all_spaces`. Block definition contents are not listed.
- `list_block_entities`: List all entities inside a block definition with their geometry (lines, polylines, arcs, circles, ellipses, hatches, splines, text, points, solids/faces, dimensions, and nested block references), with optional `recursive`, `object_type`, and `layer` filters.
- `save_drawing`: Save the drawing
- `process_command`: Process natural language commands

## Project Structure

```
CAD-MCP/
├── imgs/                # Images and video resources
│   └── CAD-mcp.mp4     # Demo video
├── requirements.txt     # Project dependencies
└── src/                 # Source code
    ├── __init__.py     # Package initialization
    ├── cad_controller.py # CAD controller
    ├── config.json     # Configuration file
    ├── nlp_processor.py # Natural language processor
    └── server.py       # Server implementation
```

## License

MIT License
