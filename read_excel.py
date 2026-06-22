import openpyxl, json

wb = openpyxl.load_workbook('C:/Users/acer/Downloads/Tally List of Ledger, Stock Items (1).xlsx')
ws = wb['Stock Summary']

products = []
for row in ws.iter_rows(min_row=12, values_only=True):
    name = row[0]
    qty  = row[1]
    rate = row[2]
    val  = row[3]
    if name and str(name).strip():
        products.append({
            'name': str(name).strip(),
            'quantity': float(qty) if qty is not None else 0,
            'rate': float(rate) if rate is not None else 0,
            'value': float(val) if val is not None else 0
        })

print('Total products:', len(products))
for p in products[:15]:
    print(p)

with open('D:/avva/products_from_excel.json', 'w', encoding='utf-8') as f:
    json.dump(products, f, ensure_ascii=False, indent=2)

print('Saved to products_from_excel.json')
