import openpyxl as xl

# Load the workbook
wb = xl.load_workbook("transactions.xlsx")
sheet = wb.active

# Loop through rows, starting from 2 to skip header
for row in range(2, sheet.max_row + 1):
    original_amount = sheet.cell(row, 3).value

    # Only process numeric values
    if isinstance(original_amount, (int, float)):
        # Apply 10% 
        with_markup = original_amount * 1.1
        sheet.cell(row, 4).value = with_markup

        # Divide by 2 for column E
        final_value = with_markup / 2
        sheet.cell(row, 5).value = final_value

# Save into a new file
wb.save("transactions_updated.xlsx")

print("Done updating Excel")
