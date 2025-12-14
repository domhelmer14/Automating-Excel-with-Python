# Automating the boring stuff
# Automating Excel with Python
# This script reads an Excel file, updates values, and saves a new file.

import openpyxl

# Load workbook
wb = openpyxl.load_workbook("grades.xlsx")
sheet = wb.active

# Example: Add 5 points to every student's grade
for row in range(2, sheet.max_row + 1):  # skip header row
    grade_cell = sheet.cell(row=row, column=2)  # column 2 = grades
    grade_cell.value = grade_cell.value + 5

# Save updated workbook
wb.save("updated_grades.xlsx")

print("Grades updated successfully! Check updated_grades.xlsx")
