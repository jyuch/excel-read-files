import openpyxl


def main():
    wb = openpyxl.Workbook()
    sheet = wb.active

    for it in range(1, 5):
        sheet.cell(it, 1).value = it
        sheet.cell(it, 2).value = it + 1
        sheet.cell(it, 3).value = f"=A{it}+B{it}"

    wb.save("05_formula_no_value.xlsx")


if __name__ == "__main__":
    main()
