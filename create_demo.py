"""Create a synthetic workbook with the columns expected by the analyzer."""
from openpyxl import Workbook

book = Workbook()
sheet = book.active
sheet["Q1"] = "Diagnosis"
sheet["R1"] = "Medication"
sheet["Q2"] = "Hypertenson"
sheet["R2"] = "Metformn"
sheet["Q3"] = "Asthma"
sheet["R3"] = "Albuterol"
book.save("demo.xlsx")
