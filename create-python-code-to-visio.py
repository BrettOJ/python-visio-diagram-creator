import json
from pathlib import Path


def py_string(value):
    return repr(value if value is not None else "")


def safe_number(value, default=0):
    if value is None:
        return default
    return value


def generate_redraw_script(model_json, output_py, output_vsdx):
    model_json = Path(model_json)
    output_py = Path(output_py)

    model = json.loads(model_json.read_text(encoding="utf-8"))

    lines = []

    lines.append("import win32com.client")
    lines.append("")
    lines.append("")
    lines.append("def set_cell_formula(shape, cell_name, formula):")
    lines.append("    if formula is None:")
    lines.append("        return")
    lines.append("    try:")
    lines.append("        shape.CellsU(cell_name).FormulaU = formula")
    lines.append("    except Exception:")
    lines.append("        pass")
    lines.append("")
    lines.append("")
    lines.append("def set_cell_result(shape, cell_name, value):")
    lines.append("    if value is None:")
    lines.append("        return")
    lines.append("    try:")
    lines.append("        shape.CellsU(cell_name).ResultIU = value")
    lines.append("    except Exception:")
    lines.append("        pass")
    lines.append("")
    lines.append("")
    lines.append("def add_box(page, text, pin_x, pin_y, width, height, angle=0, fill_foregnd=None, line_color=None, line_weight=None):")
    lines.append("    left = pin_x - width / 2")
    lines.append("    bottom = pin_y - height / 2")
    lines.append("    right = pin_x + width / 2")
    lines.append("    top = pin_y + height / 2")
    lines.append("")
    lines.append("    shape = page.DrawRectangle(left, bottom, right, top)")
    lines.append("    shape.Text = text or ''")
    lines.append("")
    lines.append("    set_cell_result(shape, 'PinX', pin_x)")
    lines.append("    set_cell_result(shape, 'PinY', pin_y)")
    lines.append("    set_cell_result(shape, 'Width', width)")
    lines.append("    set_cell_result(shape, 'Height', height)")
    lines.append("    set_cell_result(shape, 'Angle', angle)")
    lines.append("")
    lines.append("    set_cell_formula(shape, 'FillForegnd', fill_foregnd)")
    lines.append("    set_cell_formula(shape, 'LineColor', line_color)")
    lines.append("    set_cell_formula(shape, 'LineWeight', line_weight)")
    lines.append("")
    lines.append("    return shape")
    lines.append("")
    lines.append("")
    lines.append("def add_connector_by_glue(page, from_shape, to_shape, label=None):")
    lines.append("    connector = page.Drop(page.Application.ConnectorToolDataObject, 0, 0)")
    lines.append("")
    lines.append("    # Glue connector endpoints to the center of each shape.")
    lines.append("    # You can change PinX to specific connection points if required.")
    lines.append("    connector.CellsU('BeginX').GlueTo(from_shape.CellsU('PinX'))")
    lines.append("    connector.CellsU('EndX').GlueTo(to_shape.CellsU('PinX'))")
    lines.append("")
    lines.append("    if label:")
    lines.append("        connector.Text = label")
    lines.append("")
    lines.append("    return connector")
    lines.append("")
    lines.append("")
    lines.append("def add_connector_by_coordinates(page, begin_x, begin_y, end_x, end_y, label=None):")
    lines.append("    connector = page.DrawLine(begin_x, begin_y, end_x, end_y)")
    lines.append("    if label:")
    lines.append("        connector.Text = label")
    lines.append("    return connector")
    lines.append("")
    lines.append("")
    lines.append("def main():")
    lines.append("    visio = win32com.client.Dispatch('Visio.Application')")
    lines.append("    visio.Visible = True")
    lines.append("    doc = visio.Documents.Add('')")
    lines.append("")

    for page_index, page in enumerate(model["pages"]):
        page_var = f"page_{page_index + 1}"
        shape_map_var = f"shape_map_{page_index + 1}"

        lines.append(f"    # Page: {page['name']}")
        if page_index == 0:
            lines.append(f"    {page_var} = doc.Pages.Item(1)")
        else:
            lines.append(f"    {page_var} = doc.Pages.Add()")

        lines.append(f"    {page_var}.Name = {py_string(page['name'])}")
        lines.append(f"    {page_var}.PageSheet.CellsU('PageWidth').ResultIU = {page['width']}")
        lines.append(f"    {page_var}.PageSheet.CellsU('PageHeight').ResultIU = {page['height']}")
        lines.append(f"    {shape_map_var} = {{}}")
        lines.append("")

        for shape in page["shapes"]:
            shape_id = shape["id"]
            pin_x = safe_number(shape.get("pin_x"), 0)
            pin_y = safe_number(shape.get("pin_y"), 0)
            width = safe_number(shape.get("width"), 1)
            height = safe_number(shape.get("height"), 1)
            angle = safe_number(shape.get("angle"), 0)

            lines.append(f"    shape = add_box(")
            lines.append(f"        page={page_var},")
            lines.append(f"        text={py_string(shape.get('text'))},")
            lines.append(f"        pin_x={pin_x},")
            lines.append(f"        pin_y={pin_y},")
            lines.append(f"        width={width},")
            lines.append(f"        height={height},")
            lines.append(f"        angle={angle},")
            lines.append(f"        fill_foregnd={py_string(shape.get('fill_foregnd'))},")
            lines.append(f"        line_color={py_string(shape.get('line_color'))},")
            lines.append(f"        line_weight={py_string(shape.get('line_weight'))}")
            lines.append(f"    )")
            lines.append(f"    {shape_map_var}[{shape_id}] = shape")
            lines.append("")

        lines.append("    # Connectors")
        for connector in page["connectors"]:
            connector_data = connector.get("connector", {})
            begin = connector_data.get("begin")
            end = connector_data.get("end")
            label = connector.get("text", "")

            begin_x = safe_number(connector.get("begin_x"), 0)
            begin_y = safe_number(connector.get("begin_y"), 0)
            end_x = safe_number(connector.get("end_x"), begin_x + 1)
            end_y = safe_number(connector.get("end_y"), begin_y)

            if begin and end:
                from_shape_id = begin.get("shape_id")
                to_shape_id = end.get("shape_id")

                lines.append(f"    if {from_shape_id} in {shape_map_var} and {to_shape_id} in {shape_map_var}:")
                lines.append(f"        connector = add_connector_by_glue(")
                lines.append(f"            page={page_var},")
                lines.append(f"            from_shape={shape_map_var}[{from_shape_id}],")
                lines.append(f"            to_shape={shape_map_var}[{to_shape_id}],")
                lines.append(f"            label={py_string(label)}")
                lines.append(f"        )")
                lines.append(f"    else:")
                lines.append(f"        connector = add_connector_by_coordinates(")
                lines.append(f"            page={page_var},")
                lines.append(f"            begin_x={begin_x},")
                lines.append(f"            begin_y={begin_y},")
                lines.append(f"            end_x={end_x},")
                lines.append(f"            end_y={end_y},")
                lines.append(f"            label={py_string(label)}")
                lines.append(f"        )")
                lines.append("")
            else:
                lines.append(f"    connector = add_connector_by_coordinates(")
                lines.append(f"        page={page_var},")
                lines.append(f"        begin_x={begin_x},")
                lines.append(f"        begin_y={begin_y},")
                lines.append(f"        end_x={end_x},")
                lines.append(f"        end_y={end_y},")
                lines.append(f"        label={py_string(label)}")
                lines.append(f"    )")
                lines.append("")

    lines.append(f"    doc.SaveAs({py_string(output_vsdx)})")
    lines.append("    print('Created Visio file successfully.')")
    lines.append("")
    lines.append("")
    lines.append("if __name__ == '__main__':")
    lines.append("    main()")
    lines.append("")

    output_py.write_text("\n".join(lines), encoding="utf-8")

    print(f"[OK] Generated redraw script: {output_py}")


if __name__ == "__main__":
    generate_redraw_script(
        model_json=r"C:\Diagrams\diagram-model.json",
        output_py=r"C:\Diagrams\redraw_generated.py",
        output_vsdx=r"C:\Diagrams\redrawn-diagram.vsdx"
    )