import os.path
import pandas as pd
import os
import matplotlib.pyplot as plt
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
import random

df = pd.read_csv("data/expenses.csv")
os.makedirs("output", exist_ok=True)

ganze_kosten = df["amount"].sum()
durchschnitt_kosten = df["amount"].mean()
max_kosten = df["amount"].max()
min_kosten = df["amount"].min()
count = len(df)

kosten_by_category = df.groupby("category")["amount"].sum()
kosten_by_category = kosten_by_category.sort_values(ascending=False)
kosten_by_date = df.groupby("date")["amount"].sum()
category_prozent = (kosten_by_category / ganze_kosten * 100).round(1)

monatlich_budget = 50000
if ganze_kosten > monatlich_budget:
    budget = "Die Kosten überschreiten unser Budget"
    budget_unterschied = ganze_kosten - monatlich_budget
else:
    budget = "Budget ist ziemlich stabil!"
    budget_unterschied = monatlich_budget - ganze_kosten

größte_categorie = kosten_by_category.index[0]
größte_categorie_amount = kosten_by_category.iloc[0]
empfehlung = f"Kategorie - {größte_categorie} sollte im nächsten Monat reduziert werden "

zusammenfassung = pd.DataFrame({
    "Metric": [
        "Ganze Kosten",
        "Durchschnittliche Kosten",
        "Maximale Kosten",
        "Minimale Kosten",
        "Transaction Count",
        "Monatliches Budget",
        "Budget information",
        "Unterschied des Budgets",
        "Größte kategorie",
        "Größte Menge Kategorien"
    ],
    "Wert": [
        ganze_kosten,
        durchschnitt_kosten,
        max_kosten,
        min_kosten,
        count,
        monatlich_budget,
        budget,
        budget_unterschied,
        größte_categorie,
        größte_categorie_amount
    ]
})

def format_excel_sheet(ws):
    header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center")
    for column in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            if cell.value is not None:
                cell_length = len(str(cell.value))
                if cell_length > max_length:
                    max_length = cell_length
        ws.column_dimensions[column_letter].width = max_length + 5
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

category_summary = kosten_by_category.reset_index()
category_summary.columns = ["Kategorie", "Summe"]
category_summary["Prozent %"] = category_prozent.values

kategorie_limits = {
    "Food": 15000,
    "Transport": 2000,
    "Entertainment": 6000,
    "Clothes": 7000,
    "Health": 4000,
    "Education": 7500,
    "Phone": 500
}
category_summary["Limit"] = category_summary["Kategorie"].map(kategorie_limits)
category_summary["Unterschied"] = category_summary["Summe"] - category_summary["Limit"]
def pruf_Budget(row):
    if row["Summe"] > row["Limit"]:
        return "Limit überschritten"
    else:
        return "OK"
category_summary["Status"] = category_summary.apply(pruf_Budget, axis=1)

Graphik_ent = input("Möchten Sie eine Graphik und eine Empfehlung bekommen? - ja/nein ")
zh = random.randint(1,14)
file_name = f"output/monthly_report{zh}.xlsx"
png_name = f"output/expenses_by_category{zh}.png"

if os.path.exists(file_name):
    print(f"Das File {file_name} existiert bereits. Bitte umbenennen Sie die alte Datei. ")
else:
    with pd.ExcelWriter(f"output/monthly_report{zh}.xlsx") as writer:
        df.to_excel(writer, sheet_name="Raw Data", index=False)
        zusammenfassung.to_excel(writer, sheet_name="Summary", index=False)
        kosten_by_date.to_excel(writer, sheet_name="Daily Summary")
        category_summary.to_excel(writer, sheet_name="Category Summary", index=False)
        workbook = writer.book

        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            format_excel_sheet(worksheet)

if Graphik_ent != "ja":
    print("Ihre Empfehlung wurde nicht erstellt!")
else:
    empfehlung_file = f"output/summary_{zh}.txt"
    with open(empfehlung_file, "w", encoding="utf-8") as file:
        file.write(f"Ganze Kosten: {ganze_kosten}\n")
        if ganze_kosten > monatlich_budget:
            file.write(f"Budget überschritten: {budget_unterschied}\n")
        else:
            file.write(f"Verbleibendes Budget: {budget_unterschied}\n")
        file.write(f"Größte Kategorie: {größte_categorie}\n")
        file.write(f"Die Empfehlung wäre: {empfehlung}\n")

if os.path.exists(png_name):
    print(f"Das Foto {png_name} existiert bereits. Bitte umbenennen Sie das alte Foto. ")
elif Graphik_ent != "ja":
    print("Ihre Graphik wurde nicht erstellt!")
else:
    plt.figure(figsize=(12, 8))
    kosten_by_category.plot(kind="bar")
    plt.title("Expenses by Category")
    plt.xlabel("Category")
    plt.ylabel("Amount")
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    plt.savefig(f"output/expenses_by_category{zh}.png")
    plt.close

print(f"Report wurde erfolgreich erstellt: {file_name}")
print(f"Ganze Kosten: {ganze_kosten}")
print(f"Die größte kategorie : {größte_categorie}")
print(f"Budget information: {budget}")