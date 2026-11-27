import openpyxl

excel_file = "ОСН__Калькулятор_ГК_26_с_17_09_2026.xlsx"
workbook = openpyxl.load_workbook(excel_file, data_only=False)

print("ВСЕ ЛИСТЫ В ФАЙЛЕ:")
for i, name in enumerate(workbook.sheetnames, 1):
    sheet = workbook[name]
    # Считаем, сколько формул на листе
    formulas = [
        f"{cell.coordinate}: {cell.value}"
        for row in sheet.iter_rows()
        for cell in row
        if isinstance(cell.value, str) and cell.value.startswith("=")
    ]
    print(f"{i}. {name} (всего формул: {len(formulas)})")
    
    # Если это не гигантский справочник (меньше 1000 формул), выводим первые 20 штук
    if 0 < len(formulas) < 1000 and name not in ["ПК", "Калькулятор"]:
        print("   Примеры формул:", " | ".join(formulas[:15]))