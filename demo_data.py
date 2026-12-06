"""Synthetic workbooks for demonstrating the dashboard without company data."""
from io import BytesIO
from openpyxl import Workbook
from update_catalogue import CAT_FIELDS, FARM_FIELDS

def demo_workbooks():
    def workbook_bytes(title, headers, records):
        wb = Workbook()
        ws = wb.active
        ws.title = title
        ws.append(headers)
        for record in records:
            ws.append(record)
        stream = BytesIO()
        wb.save(stream)
        wb.close()
        return stream.getvalue()

    products = [
        [1, "Palak / Spinach", "250 g", "DEMO-01", 20, 25, 10, 250, "g", "Vegetables", "Leafy", "Enabled"],
        [2, "Yellow Capsicum", "250 g", "DEMO-02", 35, 40, 8, 250, "g", "Vegetables", "Peppers", "Enabled"],
        [3, "Rose Apple", "500 g", "DEMO-03", 40, 50, 5, 500, "g", "Fruits", "Fruit", "Enabled"],
        [4, "Green Lettuce", "250 g", "DEMO-04", 25, 30, 7, 250, "g", "Vegetables", "Leafy", "Enabled"],
        [5, "Green Lettuce", "250 g", "DEMO-05", 26, 32, 8, 250, "g", "Vegetables", "Leafy", "Enabled"],
        [6, "Raw Banana", "1 piece", "DEMO-06", 10, 12, 12, 1, "piece", "Vegetables", "Other", "Enabled"],
    ]
    deliveries = [
        ["Spinach", "Vegetables", 4, "g", 250, 4, 22, 28],
        ["Yellow Capsicun", "Vegetables", 2, "kg", .25, 8, 36, 42],
        ["Rose Apple", "Fruits", 1, "kg", .25, 4, 30, 35],
        ["Lettuce Green", "Vegetables", 500, "g", 250, 2, 27, 32],
        ["Mint Leaves", "Vegetables", 2, "kg", .25, 8, 10, 15],
        ["Raw Banana", "Vegetables", 3, "piece", 1, 3, None, 15],
    ]
    # Use the literal delivery quantity convention; the first example has 1 kg
    # delivered as four 250 g packs, illustrating the unit/pack-count warning.
    deliveries[0][2:6] = [1, "kg", .25, 4]
    return (
        workbook_bytes("Products", CAT_FIELDS, products),
        workbook_bytes("Product Orders", FARM_FIELDS, deliveries),
    )
