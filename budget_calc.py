import tkinter as tk
from tkinter import messagebox

from openpyxl import Workbook
from openpyxl.chart import PieChart, Reference
import openpyxl

import app_help
from excel_doc import ExcelDocument


class BudgetMaker:
    def __init__(self, file_exists=False, document=None):
        self.document = document if document is not None else ExcelDocument()
        self.excel_file = "InterestCalculation.xlsx"
        self.salary = -1.0
        self.family_size = -1
        self.pets = -1
        self.cars = -1
        self.mortgage_rent = -1.0
        self.car_loan = -1.0
        self.other_debt = -1.0
        self.utilities = -1.0
        self.insurance = -1.0
        self.food = -1.0
        self.copays = -1.0
        self.giving = -1.0
        self.investments = -1.0
        self.extra = -1.0
        self.file_exists = file_exists
    
    def parse_float(self, raw_value):
        if raw_value is None:
            raise ValueError("Missing value")
        if isinstance(raw_value, (int, float)):
            return float(raw_value)
        raw_value = raw_value.strip().replace(",", "")
        if raw_value.endswith("%"):
            raw_value = raw_value[:-1]
        if raw_value.startswith("$"):
            raw_value = raw_value[1:]
        return float(raw_value)
    
    def parse_int(self, raw_value):
        if raw_value is None:
            raise ValueError("Missing value")
        if isinstance(raw_value, (int)):
            return int(raw_value)
        raw_value = raw_value.strip().replace(",", "")
        if raw_value.endswith("%"):
            raw_value = raw_value[:-1]
        if raw_value.startswith("$"):
            raw_value = raw_value[1:]
        return int(raw_value)
    
    def create_gui(self):
        window = tk.Toplevel()
        window.title("Budget Calculator")
        window.geometry("800x460")
        window.resizable(False, False)

        header = tk.Label(
            window,
            text="Budget Calculator",
            font=("Segoe UI", 16, "bold"),
            wraplength=420,
            justify="center",
            pady=12,
        )
        header.pack()

        instructions = tk.Label(
            window,
            text="Enter your budget details below and click Calculate. Enter a \"0\" into boxes that aren't relevant to your budget.",
            font=("Segoe UI", 10),
            wraplength=420,
            justify="center",
        )
        instructions.pack(pady=(0, 10))  

        inv_frame = tk.Frame(window)
        inv_frame.pack(padx=20, pady=8, fill = "x")

        take_home_label = tk.Label(inv_frame, text="Monthly post-tax take home pay ($):", anchor="w")
        take_home_label.grid(row=0, column=0, sticky="w", pady=6)
        take_home_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 1))
        self.take_home_entry = tk.Entry(inv_frame, width=28)
        self.take_home_entry.grid(row=0, column=1, pady=6)

        family_label = tk.Label(inv_frame, text="Number of people in Family:", anchor="w")
        family_label.grid(row=1, column=0, sticky="w", pady=6)
        family_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 2))
        self.family_entry = tk.Entry(inv_frame, width=28)
        self.family_entry.grid(row=1, column=1, pady=6)

        pets_label = tk.Label(inv_frame, text="Number of pets you own:", anchor="w")
        pets_label.grid(row=2, column=0, sticky="w", pady=6)
        pets_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 3))
        self.pets_entry = tk.Entry(inv_frame, width=28)
        self.pets_entry.grid(row=2, column=1, pady=6)

        cars_label = tk.Label(inv_frame, text="Number of cars you own:", anchor="w")
        cars_label.grid(row=3, column=0, sticky="w", pady=6)
        cars_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 4))
        self.cars_entry = tk.Entry(inv_frame, width=28)
        self.cars_entry.grid(row=3, column=1, pady=6)

        mortrent_label = tk.Label(inv_frame, text="Monthly mortgage/rent payment ($):", anchor="w")
        mortrent_label.grid(row=4, column=0, sticky="w", pady=6)
        mortrent_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 5))
        self.mortrent_entry = tk.Entry(inv_frame, width=28)
        self.mortrent_entry.grid(row=4, column=1, pady=6)

        car_loan_label = tk.Label(inv_frame, text="Monthly car loan payment ($):", anchor="w")
        car_loan_label.grid(row=5, column=0, sticky="w", pady=6)
        car_loan_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 6))
        self.car_loan_entry = tk.Entry(inv_frame, width=28)
        self.car_loan_entry.grid(row=5, column=1, pady=6)

        other_debt_label = tk.Label(inv_frame, text="Monthly other debt payments ($):", anchor="w")
        other_debt_label.grid(row=6, column=0, sticky="w", pady=6)
        other_debt_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 7))
        self.other_debt_entry = tk.Entry(inv_frame, width=28)
        self.other_debt_entry.grid(row=6, column=1, pady=6)

        utilities_label = tk.Label(inv_frame, text="Monthly utilities ($):", anchor="w")
        utilities_label.grid(row=0, column=2, sticky="w", pady=6)
        utilities_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 8))
        self.util_entry = tk.Entry(inv_frame, width=28)
        self.util_entry.grid(row=0, column=3, pady=6)

        insurance_label = tk.Label(inv_frame, text="Monthly insurance costs ($):", anchor="w")
        insurance_label.grid(row=1, column=2, sticky="w", pady=6)
        insurance_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 9))
        self.insurance_entry = tk.Entry(inv_frame, width=28)
        self.insurance_entry.grid(row=1, column=3, pady=6)

        food_label = tk.Label(inv_frame, text="Monthly food costs ($):", anchor="w")
        food_label.grid(row=2, column=2, sticky="w", pady=6)
        food_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 10))
        self.food_entry = tk.Entry(inv_frame, width=28)
        self.food_entry.grid(row=2, column=3, pady=6)

        medical_label = tk.Label(inv_frame, text="Monthly copays/medical costs ($):", anchor="w")
        medical_label.grid(row=3, column=2, sticky="w", pady=6)
        medical_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 11))
        self.med_entry = tk.Entry(inv_frame, width=28)
        self.med_entry.grid(row=3, column=3, pady=6)

        giving_label = tk.Label(inv_frame, text="Monthly giving ($):", anchor="w")
        giving_label.grid(row=4, column=2, sticky="w", pady=6)
        giving_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 12))
        self.give_entry = tk.Entry(inv_frame, width=28)
        self.give_entry.grid(row=4, column=3, pady=6)

        investments_label = tk.Label(inv_frame, text="Monthly investments ($):", anchor="w")
        investments_label.grid(row=5, column=2, sticky="w", pady=6)
        investments_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 13))
        self.invest_entry = tk.Entry(inv_frame, width=28)
        self.invest_entry.grid(row=5, column=3, pady=6)

        other_costs_label = tk.Label(inv_frame, text="Monthly other costs ($):", anchor="w")
        other_costs_label.grid(row=6, column=2, sticky="w", pady=6)
        other_costs_label.bind("<Button-1>", lambda event: app_help.get_help("Budget", 14))
        self.other_entry = tk.Entry(inv_frame, width=28)
        self.other_entry.grid(row=6, column=3, pady=6)

        self.result_label = tk.Label(window, text="", font=("Segoe UI", 10), fg="green", wraplength=420, justify="center")
        self.result_label.pack(pady=(8, 0))

        button_frame = tk.Frame(window)
        button_frame.pack(pady=16)

        calculate_button = tk.Button(
            button_frame,
            text="Calculate",
            width=16,
            command=self.on_calculate,
        )
        calculate_button.grid(row=0, column=0, padx=6)
        calculate_button.bind(
            "<Button-1>",
            lambda event: app_help.get_help("Budget", 15),
        )
        tk.Button(button_frame, text="Help", width=16, command=self.get_help).grid(row=0, column=1, padx=6)
        tk.Button(button_frame, text="Quit", width=16, command=self.on_close).grid(row=0, column=2, padx=6)

        window.protocol("WM_DELETE_WINDOW", self.on_close)
        window.grab_set()
        window.mainloop()
    
    def on_close(self):
        app_help.deactivate_help()
        self.window.destroy()

    def get_help(self):
        help_val = app_help.activate_help()
        if(help_val):
            self.result_label.config(text="In Help Mode")
        else:
            self.result_label.config(text="")
    
    def on_calculate(self):
        try:
            salary = self.parse_float(self.take_home_entry.get())
            family_size = self.parse_int(self.family_entry.get())
            pets = self.parse_int(self.pets_entry.get())
            cars = self.parse_int(self.cars_entry.get())
            mortgage_rent = self.parse_float(self.mortrent_entry.get())
            car_loan = self.parse_float(self.car_loan_entry.get())
            other_debt = self.parse_float(self.other_debt_entry.get())
            utilities = self.parse_float(self.util_entry.get())
            insurance = self.parse_float(self.insurance_entry.get())
            food = self.parse_float(self.food_entry.get())
            copays = self.parse_float(self.med_entry.get())
            giving = self.parse_float(self.give_entry.get())
            investments = self.parse_float(self.invest_entry.get())
            extra = self.parse_float(self.other_entry.get())
        except ValueError:
            messagebox.showerror("Input error", "Please enter valid numeric values for all fields.")
            return
        
        if salary <= 0.0 or food <= 0.0:
            messagebox.showerror("Salary and food must be positive")
            return
        
        if family_size <= 0:
            messagebox.showerror("You count as a family member.")
            return
        
        if pets < 0 or cars < 0:
            messagebox.showerror("Cars and pets cannot be negative.")
            return
        
        if mortgage_rent < 0.0 or car_loan < 0.0 or other_debt < 0.0 or utilities < 0.0 or insurance < 0.0 or copays < 0.0 or giving < 0.0 or investments < 0.0 or extra < 0.0:
            messagebox.showerror("All responses must be greater than or equal to 0")
            return
        
        self.salary = salary
        self.family_size = family_size
        self.pets = pets
        self.cars = cars
        self.mortgage_rent = mortgage_rent
        self.car_loan = car_loan
        self.other_debt = other_debt
        self.utilities = utilities
        self.insurance = insurance
        self.food = food
        self.copays = copays
        self.giving = giving
        self.investments = investments
        self.extra = extra

        budget_types = ["monthly pay", "people supported", "pets supported", "cars owned", "mortgage or rent", "auto payments", "debt payments", "utilities", "insurance", "food", "medical", "giving", "investments", "extra"]
        budget_information = [self.salary, self.family_size, self.pets, self.cars, self.mortgage_rent, self.car_loan, self.other_debt, self.utilities, self.insurance, self.food, self.copays, self.giving, self.investments, self.extra]

        self.file_exists = self.generate_budget_document(budget_types, budget_information)
        self.result_label.config(text="Results saved to InterestCalculation.xlsx")
        messagebox.showinfo("Budget document complete", "Budget saved to InterestCalculation.xlsx.")

    def generate_budget_document(self, types, info):
        workbook = None
        worksheet = None

        giving_ten_percent = info[0] / 10
        food_cost_min = info[1] * 250
        extras_cost_min = info[1] * 20 + 60
        pet_cost_min = info[2] * 20
        pet_insurance_min = info[2] * 20
        insurance_min = info[3] * 50 + 150
        
        if(not self.file_exists):
            workbook = Workbook()
            worksheet = workbook.active
            self.file_exists = True
        else:
            workbook = openpyxl.load_workbook(self.excel_file)
            worksheet = workbook.create_sheet()
        
        worksheet.title = "Budget creator $%.2f" % info[0]

        worksheet["A1"] = "Budget calculation"
        worksheet["A2"] = "Monthly pay: $%.2f" % info[0]
        worksheet["C1"] = "Current Spending"
        worksheet["D1"] = "Frugal Chart"
        worksheet["E1"] = "Generous Chart"
        money_format = "$#,##0.00"

        for i in range(len(types)):
            worksheet["B%d" % (i + 2)] = types[i]
        
        worksheet["B16"] = "Total expenditures"
        worksheet["B17"] = "Remaining Funds"

        for c in "CDE":
            worksheet[c + "2"] = info[0]
            worksheet[c + "2"].number_format = money_format
            worksheet[c + "3"] = info[1]
            worksheet[c + "4"] = info[2]
            worksheet[c + "5"] = info[3]
            worksheet[c + "6"] = info[4]
            worksheet[c + "7"] = info[5]
            worksheet[c + "8"] = info[6]
            worksheet[c + "9"] = info[7]
            worksheet[c + "12"] = info[10]
        
        worksheet["C10"] = info[8]
        worksheet["C11"] = info[9]
        worksheet["C13"] = info[11]
        worksheet["C14"] = info[12]
        worksheet["C15"] = info[13]
        worksheet["C16"] = f"=SUM(C6:C15)"
        worksheet["C17"] = f"=C2-C16"
        worksheet["D10"] = insurance_min + pet_insurance_min
        worksheet["D11"] = food_cost_min
        worksheet["D13"] = min(100, giving_ten_percent)
        worksheet["D14"] = 250
        worksheet["D15"] = extras_cost_min + pet_cost_min
        worksheet["D16"] = f"=SUM(D6:D15)"
        worksheet["D17"] = f"=D2-D16"
        worksheet["E10"] = (insurance_min + pet_insurance_min) * 1.25
        worksheet["E11"] = food_cost_min * 1.5
        worksheet["E13"] = giving_ten_percent
        worksheet["E14"] = 1000
        worksheet["E15"] = extras_cost_min + pet_cost_min + 250
        worksheet["E16"] = f"=SUM(E6:E15)"
        worksheet["E17"] = f"=E2-E16"

        for c in "CDE":
            for i in range(6, 18):
                worksheet["%c%d" % (c, i)].number_format = money_format

        for col in worksheet.columns:
            length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if(len(str(cell.value)) > length):
                        length = len(str(cell.value))
                except:
                    pass
            worksheet.column_dimensions[column].width = length + 2
        
        self.generate_pie_chart(worksheet, 2, 3)
        self.generate_pie_chart(worksheet, 2, 4)
        self.generate_pie_chart(worksheet, 2, 5)
        page_info = []
        for row in worksheet.iter_rows(values_only=True):
            page_info.append(list(row))
        self.document.create_page(page_info)
        workbook.save(self.excel_file)
        print("Finished creating budget documents.")

            
        return self.file_exists
    
    def generate_pie_chart(self, worksheet, label_col, data_col):
        chart = PieChart()
        labels = Reference(worksheet, min_col=label_col, min_row=6, max_row=15)
        data = Reference(worksheet, min_col=data_col, min_row=5, max_row=15)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(labels)
        if data_col == 3:
            chart.title = "Current Budget Makeup"
            worksheet.add_chart(chart, "H3")
        elif data_col == 4:
            chart.title = "Frugal Budget Makeup"
            worksheet.add_chart(chart, "H19")
        elif data_col == 5:
            chart.title = "Generous Budget Makeup"
            worksheet.add_chart(chart, "Q19")
        return


def budget_maker(document_or_file_exists=None):
    if isinstance(document_or_file_exists, ExcelDocument):
        calculator = BudgetMaker(document=document_or_file_exists)
    else:
        calculator = BudgetMaker(file_exists=document_or_file_exists)
    calculator.create_gui()
    return calculator.file_exists