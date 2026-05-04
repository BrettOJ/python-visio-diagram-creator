def extract_connectors(page):
    connectors = []

    for shape in page.Shapes:
        if not shape.OneD:
            continue

        connector = {
            "id": shape.ID,
            "name": shape.Name,
            "text": shape.Text.strip() if shape.Text else "",
            "from_shape_id": None,
            "to_shape_id": None,
            "from_shape_name": None,
            "to_shape_name": None,
        }

        try:
            connects = shape.Connects

            connected_shapes = []

            for i in range(1, connects.Count + 1):
                conn = connects.Item(i)

                try:
                    to_shape = conn.ToSheet
                    if to_shape:
                        connected_shapes.append({
                            "id": to_shape.ID,
                            "name": to_shape.Name,
                            "text": to_shape.Text.strip() if to_shape.Text else ""
                        })
                except Exception:
                    pass

            if len(connected_shapes) >= 1:
                connector["from_shape_id"] = connected_shapes[0]["id"]
                connector["from_shape_name"] = connected_shapes[0]["name"]

            if len(connected_shapes) >= 2:
                connector["to_shape_id"] = connected_shapes[1]["id"]
                connector["to_shape_name"] = connected_shapes[1]["name"]

        except Exception as ex:
            print(f"Failed to read connector {shape.ID}: {ex}")

        connectors.append(connector)

    return connectors