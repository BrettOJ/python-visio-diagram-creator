import win32com.client
import json
import re
from pathlib import Path


def safe_name(value: str) -> str:
    """
    Convert a Visio or Azure name into a Terraform-safe local name.
    """
    value = value.strip().lower()
    value = re.sub(r"[^a-z0-9_]+", "_", value)
    value = re.sub(r"_+", "_", value)
    return value.strip("_")


def get_cell_value(shape, cell_name: str):
    """
    Safely get a ShapeSheet cell value.
    """
    try:
        if shape.CellExistsU(cell_name, 0):
            return shape.CellsU(cell_name).ResultStr("")
    except Exception:
        pass
    return None


def get_shape_data(shape):
    """
    Extract Shape Data / Custom Properties from a Visio shape.

    In Visio ShapeSheet, Shape Data fields are stored as Prop.<name>.
    """
    data = {}

    try:
        section = shape.SectionExists(243, 0)  # visSectionProp = 243
        if not section:
            return data

        row_count = shape.RowCount(243)

        for row in range(row_count):
            try:
                # Row name usually maps to Prop.<name>
                row_name = shape.RowNameU(243, row)
                label_cell = f"Prop.{row_name}.Label"
                value_cell = f"Prop.{row_name}.Value"

                label = get_cell_value(shape, label_cell)
                value = get_cell_value(shape, value_cell)

                key = label or row_name
                if key:
                    data[key] = value

            except Exception:
                continue

    except Exception:
        pass

    return data


def extract_shapes(page):
    shapes = []

    for shape in page.Shapes:
        try:
            shape_data = get_shape_data(shape)

            item = {
                "id": shape.ID,
                "name": shape.Name,
                "name_u": shape.NameU,
                "text": shape.Text.strip() if shape.Text else "",
                "master": shape.Master.Name if shape.Master else None,
                "master_u": shape.Master.NameU if shape.Master else None,
                "shape_data": shape_data,
                "pin_x": get_cell_value(shape, "PinX"),
                "pin_y": get_cell_value(shape, "PinY"),
                "width": get_cell_value(shape, "Width"),
                "height": get_cell_value(shape, "Height"),
                "is_connector": bool(shape.OneD),
            }

            shapes.append(item)

        except Exception as ex:
            print(f"Failed to read shape {shape.ID}: {ex}")

    return shapes


def extract_visio_model(vsdx_path: str, output_json: str):
    visio = win32com.client.Dispatch("Visio.Application")
    visio.Visible = False

    doc = None

    try:
        doc = visio.Documents.Open(vsdx_path)

        model = {
            "source_file": vsdx_path,
            "pages": []
        }

        for page in doc.Pages:
            page_model = {
                "page_id": page.ID,
                "page_name": page.Name,
                "shapes": extract_shapes(page)
            }

            model["pages"].append(page_model)

        Path(output_json).write_text(
            json.dumps(model, indent=2),
            encoding="utf-8"
        )

        print(f"Extracted Visio model to {output_json}")

    finally:
        if doc:
            doc.Close()

        visio.Quit()


if __name__ == "__main__":
    extract_visio_model(
        r"C:\diagrams\azure-network.vsdx",
        r"C:\diagrams\azure-network-model.json"
    )