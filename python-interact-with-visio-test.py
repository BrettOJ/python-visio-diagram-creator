import win32com.client

visio = win32com.client.Dispatch("Visio.Application")
visio.Visible = False

doc = visio.Documents.Open(r"C:\path\to\diagram.vsdx")

for page in doc.Pages:
    print(f"Page: {page.Name}")

    for shape in page.Shapes:
        print(f"Shape: {shape.ID} - {shape.Name} - {shape.Text}")

doc.Close()
visio.Quit()