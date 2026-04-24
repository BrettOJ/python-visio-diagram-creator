import json
from pathlib import Path
import win32com.client


def get_cell_result(shape, cell_name, default=None):
    try:
        return shape.CellsU(cell_name).ResultIU
    except Exception:
        return default


def get_cell_formula(shape, cell_name, default=None):
    try:
        return shape.CellsU(cell_name).FormulaU
    except Exception:
        return default


def safe_text(shape):
    try:
        return shape.Text
    except Exception:
        return ""


def safe_master_name(shape):
    try:
        if shape.Master is not None:
            return shape.Master.NameU
    except Exception:
        pass
    return None


def read_basic_shape(shape):
    """
    Reads common Visio shape properties.
    Coordinates are in internal Visio units, normally inches.
    """
    return {
        "id": shape.ID,
        "name": shape.Name,
        "name_u": shape.NameU,
        "master": safe_master_name(shape),
        "text": safe_text(shape),

        "pin_x": get_cell_result(shape, "PinX"),
        "pin_y": get_cell_result(shape, "PinY"),
        "width": get_cell_result(shape, "Width"),
        "height": get_cell_result(shape, "Height"),
        "angle": get_cell_result(shape, "Angle", 0),

        "begin_x": get_cell_result(shape, "BeginX"),
        "begin_y": get_cell_result(shape, "BeginY"),
        "end_x": get_cell_result(shape, "EndX"),
        "end_y": get_cell_result(shape, "EndY"),

        "fill_foregnd": get_cell_formula(shape, "FillForegnd"),
        "line_color": get_cell_formula(shape, "LineColor"),
        "line_weight": get_cell_formula(shape, "LineWeight"),

        "one_d": bool(shape.OneD),
        "type": shape.Type,
    }


def read_page_connections(page):
    """
    Reads Visio page.Connects and builds endpoint mappings for connectors.

    For connectors, Visio usually stores:
      - BeginX / BeginY glued to the source shape
      - EndX / EndY glued to the target shape

    The Connects collection tells us which connector cell is glued to which target shape.
    """
    connector_map = {}

    for connect in page.Connects:
        try:
            from_shape = connect.FromSheet
            to_shape = connect.ToSheet
            from_cell = connect.FromCell.NameU
            to_cell = connect.ToCell.NameU

            connector_id = from_shape.ID

            if connector_id not in connector_map:
                connector_map[connector_id] = {
                    "connector_id": connector_id,
                    "begin": None,
                    "end": None,
                    "raw_connections": []
                }

            raw = {
                "from_shape_id": from_shape.ID,
                "from_shape_name": from_shape.NameU,
                "from_cell": from_cell,
                "to_shape_id": to_shape.ID,
                "to_shape_name": to_shape.NameU,
                "to_cell": to_cell
            }

            connector_map[connector_id]["raw_connections"].append(raw)

            # Most dynamic connectors use BeginX and EndX as the useful endpoint cells.
            # BeginY / EndY may also appear, but BeginX / EndX are usually enough
            # to identify the connected shape.
            if from_cell in ("BeginX", "BeginY"):
                connector_map[connector_id]["begin"] = {
                    "shape_id": to_shape.ID,
                    "shape_name": to_shape.NameU,
                    "to_cell": to_cell
                }

            elif from_cell in ("EndX", "EndY"):
                connector_map[connector_id]["end"] = {
                    "shape_id": to_shape.ID,
                    "shape_name": to_shape.NameU,
                    "to_cell": to_cell
                }

        except Exception as ex:
            print(f"[WARN] Could not read one connection: {ex}")

    return connector_map


def read_group_shapes(shape):
    """
    Recursively reads sub-shapes inside a group.
    This keeps the grouped shape visible in the model, but also captures children.
    """
    children = []

    try:
        if shape.Shapes.Count > 0:
            for child in shape.Shapes:
                child_data = read_basic_shape(child)
                child_data["children"] = read_group_shapes(child)
                children.append(child_data)
    except Exception:
        pass

    return children


def read_page(page):
    print(f"[INFO] Reading page: {page.Name}")

    page_data = {
        "name": page.Name,
        "width": page.PageSheet.CellsU("PageWidth").ResultIU,
        "height": page.PageSheet.CellsU("PageHeight").ResultIU,
        "shapes": [],
        "connectors": []
    }

    connection_map = read_page_connections(page)

    for shape in page.Shapes:
        shape_data = read_basic_shape(shape)

        if shape.OneD:
            connector_info = connection_map.get(shape.ID, {})

            shape_data["connector"] = {
                "begin": connector_info.get("begin"),
                "end": connector_info.get("end"),
                "raw_connections": connector_info.get("raw_connections", [])
            }

            page_data["connectors"].append(shape_data)
        else:
            shape_data["children"] = read_group_shapes(shape)
            page_data["shapes"].append(shape_data)

    return page_data


def read_visio_file(input_file, output_json):
    input_file = Path(input_file)
    output_json = Path(output_json)

    if not input_file.exists():
        raise FileNotFoundError(f"Input file does not exist: {input_file}")

    visio = win32com.client.Dispatch("Visio.Application")
    visio.Visible = False

    doc = None

    try:
        doc = visio.Documents.Open(str(input_file))

        model = {
            "source_file": str(input_file),
            "pages": []
        }

        for page in doc.Pages:
            model["pages"].append(read_page(page))

        output_json.write_text(
            json.dumps(model, indent=2),
            encoding="utf-8"
        )

        print(f"[OK] Exported Visio model to: {output_json}")

    finally:
        if doc is not None:
            doc.Close()

        visio.Quit()


if __name__ == "__main__":
    read_visio_file(
        input_file=r"C:\Diagrams\source-diagram.vsdx",
        output_json=r"C:\Diagrams\diagram-model.json"
    )