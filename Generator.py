import pandas as pd
import random as r
from openpyxl import load_workbook

def generate(file):

    file_path = file
    def number(lower, upper, step):
        chance = r.randint(1, 20)
        if chance == 13:
            odds = r.randint(1, 10)
            if odds >= 4:
                num = r.randrange(lower // 4, lower, step)
            else:
                num = r.randrange(upper, upper * 2, step)
        else:
            num = r.randrange(lower, upper, step)
        return num

    data = [["Month","Black Coffee", "Classic Latte", "Vanilla Cold Brew", "Caramel Mocha", "Cappuccino", "Total"],
          ["Jan", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B2:F2)"],
          ["Feb", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B3:F3)"],
          ["Mar", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B4:F4)"],
            ["Total", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)", "=SUM(E2:E4)", "=SUM(F2:F4)", "=SUM(B5:F5)"],
            ["Sales", "=SUM(B2:B4) / 4", "=SUM(C2:C4) / 5", "=SUM(D2:D4) / 5", "=SUM(E2:E4) / 6", "=SUM(F2:F4) / 3", "=SUM(B6:F6)"]]
    q2_data = [["Month","Black Coffee", "Classic Latte", "Vanilla Cold Brew", "Caramel Mocha", "Cappuccino", "Total"],
          ["Apr", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B2:F2)"],
          ["May", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B3:F3)"],
          ["Jun", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B4:F4)"],
            ["Total", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)", "=SUM(E2:E4)", "=SUM(F2:F4)", "=SUM(B5:F5)"],
            ["Sales", "=SUM(B2:B4) / 4", "=SUM(C2:C4) / 5", "=SUM(D2:D4) / 5", "=SUM(E2:E4) / 6", "=SUM(F2:F4) / 3", "=SUM(B6:F6)"]]
    q3_data = [["Month","Black Coffee", "Classic Latte", "Vanilla Cold Brew", "Caramel Mocha", "Cappuccino", "Total"],
          ["Jul", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B2:F2)"],
          ["Aug", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B3:F3)"],
          ["Sep", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B4:F4)"],
            ["Total", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)", "=SUM(E2:E4)", "=SUM(F2:F4)", "=SUM(B5:F5)"],
            ["Sales", "=SUM(B2:B4) / 4", "=SUM(C2:C4) / 5", "=SUM(D2:D4) / 5", "=SUM(E2:E4) / 6", "=SUM(F2:F4) / 3", "=SUM(B6:F6)"]]
    q4_data = [["Month","Black Coffee", "Classic Latte", "Vanilla Cold Brew", "Caramel Mocha", "Cappuccino", "Total"],
          ["Oct", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B2:F2)"],
          ["Nov", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B3:F3)"],
          ["Dec", number(1500, 5300, 4), number(1500,5300, 5), number(1500, 5300, 5), number(1500, 5300, 6), number(1500, 5300, 3), "=SUM(B4:F4)"],
            ["Total", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)", "=SUM(E2:E4)", "=SUM(F2:F4)", "=SUM(B5:F5)"],
            ["Sales", "=SUM(B2:B4) / 4", "=SUM(C2:C4) / 5", "=SUM(D2:D4) / 5", "=SUM(E2:E4) / 6", "=SUM(F2:F4) / 3", "=SUM(B6:F6)"]]
    annual_data = [data[0]] + data[1:4] + q2_data[1:4] + q3_data[1:4] + q4_data[1:4]
    annual_data.append(["Total", "=SUM(B2:B13)", "=SUM(C2:C13)", "=SUM(D2:D13)", "=SUM(E2:E13)", "=SUM(F2:F13)", "=SUM(G2:G13)"])



    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        pd.DataFrame(data[1:], columns=data[0]).to_excel(writer, sheet_name="Q1", index=False)
        pd.DataFrame(q2_data[1:], columns=q2_data[0]).to_excel(writer, sheet_name="Q2", index=False)
        pd.DataFrame(q3_data[1:], columns=q3_data[0]).to_excel(writer, sheet_name="Q3", index=False)
        pd.DataFrame(q4_data[1:], columns=q4_data[0]).to_excel(writer, sheet_name="Q4", index=False)
        pd.DataFrame(annual_data[1:], columns=annual_data[0]).to_excel(writer, sheet_name="Annual", index=False)


    wb = load_workbook(file_path)

    for sheet in wb.worksheets:
        ws = sheet

        # auto width
        for col in ws.columns:
            max_length = max(len(str(cell.value)) if cell.value else 0 for cell in col)
            ws.column_dimensions[col[0].column_letter].width = max_length + 2

        # accounting format for numbers
        for row in ws.iter_rows(min_row=2, min_col=2, max_row=5):
            for cell in row:
                if cell.value is not None:
                    cell.number_format = "_($* #,##0.00_)"
        if ws.title == "Annual":
            for row in ws.iter_rows(min_row=2, min_col=2, max_row=14):
                for cell in row:
                    if cell.value is not None:
                        cell.number_format = "_($* #,##0.00_)"



    wb.save(file_path)

