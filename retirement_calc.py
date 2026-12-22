import tkinter as tk
from tkinter import messagebox

import openpyxl
from openpyxl import Workbook

import app_help
from excel_doc import ExcelDocument


class RetirementDurationCalculator:
    def __init__(self, file_exists = False, document=None):
        self.document = document if document is not None else ExcelDocument()
        self.excel_file = "InterestCalculation.xlsx"
        self.current_savings = -1.0
        self.growth_rate = -1.0
        self.social_security = -1.0
        self.pension = -1.0
        self.monthly_needs = -1.0
        self.expected_years_left = -1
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
        window.title("Retirement Duration Calculator")
        window.geometry("600x460")
        window.resizable(False, False)

        header = tk.Label(
            window,
            text="Retirement Duration Calculator",
            font=("Segoe UI", 16, "bold"),
            wraplength=420,
            justify="center",
            pady=12,
        )
        header.pack()

        instructions = tk.Label(
            window,
            text="Enter your current savings and information below to make a retirement plan.",
            font=("Segoe UI", 10),
            wraplength=420,
            justify="center",
        )
        instructions.pack(pady=(0, 10))

        inv_frame = tk.Frame(window)
        inv_frame.pack(padx=20, pady=8, fill = "x")

        current_savings_label = tk.Label(inv_frame, text="Current Savings ($):", anchor="w")
        current_savings_label.grid(row=0, column=0, sticky="w", pady=6)
        current_savings_label.bind("<Button-1>", lambda event: app_help.get_help("RetDuration", 1))
        self.savings_entry = tk.Entry(inv_frame, width=28)
        self.savings_entry.grid(row=0, column=1, pady=6)

        interest_rate_label = tk.Label(inv_frame, text="Annual interest rate (%):", anchor="w")
        interest_rate_label.grid(row=1, column=0, sticky="w", pady=6)
        interest_rate_label.bind("<Button-1>", lambda event: app_help.get_help("RetDuration", 2))
        self.interest_rate_entry = tk.Entry(inv_frame, width=28)
        self.interest_rate_entry.grid(row=1, column=1, pady=6)

        needs_label = tk.Label(inv_frame, text="Monthly Needs ($):", anchor="w")
        needs_label.grid(row=2, column=0, sticky="w", pady=6)
        needs_label.bind("<Button-1>", lambda event: app_help.get_help("RetDuration", 3))
        self.needs_entry = tk.Entry(inv_frame, width=28)
        self.needs_entry.grid(row=2, column=1, pady=6)

        social_security_label = tk.Label(inv_frame, text="Social Security ($):", anchor="w")
        social_security_label.grid(row=3, column=0, sticky="w", pady=6)
        social_security_label.bind("<Button-1>", lambda event: app_help.get_help("RetDuration", 4))
        self.social_security_entry = tk.Entry(inv_frame, width=28)
        self.social_security_entry.grid(row=3, column=1, pady=6)

        pension_label = tk.Label(inv_frame, text="Pension ($):", anchor="w")
        pension_label.grid(row=4, column=0, sticky="w", pady=6)
        pension_label.bind("<Button-1>", lambda event: app_help.get_help("RetDuration", 5))
        self.retirement_entry = tk.Entry(inv_frame, width=28)
        self.retirement_entry.grid(row=4, column=1, pady=6)

        life_expectancy_label = tk.Label(inv_frame, text="Expected Remaining Life Expectancy:", anchor="w")
        life_expectancy_label.grid(row=5, column=0, sticky="w", pady=6)
        life_expectancy_label.bind("<Button-1>", lambda event: app_help.get_help("RetDuration", 6))
        self.meet_Jesus_entry = tk.Entry(inv_frame, width=28)
        self.meet_Jesus_entry.grid(row=5, column=1, pady=6)

        self.result_label = tk.Label(window, text="", font=("Segoe UI", 10), fg="green", wraplength=420, justify="center")
        self.result_label.pack(pady=(8, 0))

        button_frame = tk.Frame(window)
        button_frame.pack(pady=16)

        duration_button = tk.Button(button_frame, text="Duration", width=16, command=self.calculate_duration)
        duration_button.grid(row=0, column=0, padx=6)
        duration_button.bind("<Button-1>", lambda event: app_help.get_help("RetDuration", 7))

        scenarios_button = tk.Button(button_frame, text="Scenarios", width=16, command=self.calculate_scenarios)
        scenarios_button.grid(row=0, column=1, padx=6)
        scenarios_button.bind("<Button-1>", lambda event: app_help.get_help("RetDuration", 8))

        help_button = tk.Button(button_frame, text="Help", width=16, command=self.get_help)
        help_button.grid(row=0, column=2, padx=6)

        quit_button = tk.Button(button_frame, text="Quit", width=16, command=self.on_close)
        quit_button.grid(row=0, column=3, padx=6)
        quit_button.bind("<Button-1>", lambda event: app_help.get_help("RetDuration", 9))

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

    def simulate_vals(self, has_needs=True):
        try:
            savings = self.parse_float(self.savings_entry.get())
            interest = self.parse_float(self.interest_rate_entry.get())
            needs = self.parse_float(self.needs_entry.get())
            government_money = self.parse_float(self.social_security_entry.get())
            pension = self.parse_float(self.retirement_entry.get())
            heaven = self.parse_int(self.meet_Jesus_entry.get())
        except ValueError:
            messagebox.showerror("Input error", "Please enter valid numeric values for all fields.")
            return
        
        if savings <= 0.0:
            messagebox.showerror("Input error", "If you have negative retirement savings, then you screwed up life somewhere and I can't help you.")
            return
        
        if interest <= 0.0:
            messagebox.showerror("Input error", "Interest rate must be positive. Investments usually grow, even in retirement.")
            return
        
        if needs <= 0.0 and has_needs:
            messagebox.showerror("Input error", "You will need to spend money in retirement")
            return
        
        if government_money <= 0.0:
            messagebox.showerror("Input error", "Everyone in the USA receives social security in retirement, provided they worked in their life.")
            return
        
        if pension < 0.0:
            messagebox.showerror("Input error", "Pension must be non-negative")
            return
        
        if heaven <= 0:
            messagebox.showerror("Stupid person error", "Unless you can time-travel backwards to kill yourself, this isn't possible.")
            return
        
        self.current_savings = savings
        self.growth_rate = interest
        self.monthly_needs = needs
        self.social_security = government_money
        self.pension = pension
        self.expected_years_left = heaven

    def calculate_duration(self):
        self.simulate_vals()
        self.file_exists = self.generate_duration_document()
        self.result_label.config(text="Results saved to InterestCalculation.xlsx")
        messagebox.showinfo("Retirement Duration complete", "Retirement calculation saved to InterestCalculation.xlsx.")

    def calculate_scenarios(self):
        self.simulate_vals()
        self.file_exists = self.generate_scenarios_document()
        self.result_label.config(text="Results saved to InterestCalculation.xlsx")
        messagebox.showinfo("Retirement Scenarios complete", "Retirement calculation saved to InterestCalculation.xlsx.")
    
    def generate_duration_document(self):
        months_remaining = self.expected_years_left * 12
        current_money = self.current_savings
        monthly_interest = self.growth_rate / 12.0
        pension = self.pension
        social = self.social_security
        needs = self.monthly_needs
        end_of_money = months_remaining + 1

        money = []
        money.append(current_money)

        for i in range(months_remaining):
            current_money = max(0.0, (current_money * (1 + monthly_interest / 100.0)) + pension + social - needs)
            if(current_money == 0 and i+1 < end_of_money):
                end_of_money = i+1
            money.append(current_money)
        
        workbook = None
        worksheet = None

        if(not self.file_exists):
            workbook = Workbook()
            worksheet = workbook.active
            self.file_exists = True
        else:
            workbook = openpyxl.load_workbook(self.excel_file)
            worksheet = workbook.create_sheet()
        

        worksheet.title = "Duration %d" % int(self.current_savings)

        worksheet["A1"] = "Duration of Retirement Money"
        worksheet["A2"] = "Starting Money: $%.2f" % self.current_savings
        worksheet["A3"] = "Monthly needs: $%.2f" % needs
        worksheet["A4"] = "Growth rate: %.4f percent per month" % monthly_interest
        worksheet["A5"] = "Social Security: $%.2f" % social
        worksheet["A6"] = "Pension: $%.2f" % pension
        if end_of_money > months_remaining:
            worksheet["A7"] = "Money at end: $%.2f" % current_money
        else:
            worksheet["A7"] = "Money runs out at month %d" % end_of_money 
        worksheet["B1"] = "Month"
        worksheet["C1"] = "Money in Account Remaining"
        money_format = "$#,##0.00"

        for i in range(len(money)):
            worksheet["B%d" % (i+3)] = i
            worksheet["C%d" % (i+3)] = money[i]
            worksheet["C%d" % (i+3)].number_format = money_format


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
        

        workbook.save(self.excel_file)
        print("Finished creating retirement documents.")
        return self.file_exists
    
    def generate_scenarios_document(self):
        months_remaining = self.expected_years_left * 12
        current_money = self.current_savings
        monthly_interest = self.growth_rate / 12.0
        pension = self.pension
        social = self.social_security

        money_s1 = []
        money_s2 = []
        money_s3 = []

        scenario_one = current_money
        scenario_two = current_money
        scenario_three = current_money

        money_s1.append(scenario_one)
        money_s2.append(scenario_two)
        money_s3.append(scenario_three)

        true_interest = monthly_interest / 100.0
        scenario_one_amt = ((current_money * true_interest) / (pow(1 + true_interest, months_remaining)- 1)) * pow(1 + true_interest, months_remaining) + pension + social
        scenario_two_amt = (current_money * true_interest) + pension + social
        scenario_three_amt = pension + social

        for i in range(months_remaining):
            scenario_one = (scenario_one * (1 + true_interest)) - scenario_one_amt + pension + social
            scenario_three = (scenario_three * (1 + true_interest))
            money_s1.append(scenario_one)
            money_s2.append(scenario_two)
            money_s3.append(scenario_three)

        workbook = None
        worksheet = None

        if(not self.file_exists):
            workbook = Workbook()
            worksheet = workbook.active
            self.file_exists = True
        else:
            workbook = openpyxl.load_workbook(self.excel_file)
            worksheet = workbook.create_sheet()
        

        worksheet.title = "Retirement Money $%.2f" % current_money

        worksheet["A1"] = "Retirement Money Scenarios"
        worksheet["A2"] = "Starting Money: $%.2f" % self.current_savings
        worksheet["A3"] = "Growth rate: %.4f percent per month" % monthly_interest
        worksheet["A4"] = "Social Security: $%.2f" % social
        worksheet["A5"] = "Pension: $%.2f" % pension
        worksheet["A6"] = "Money to last %d months: $%.2f" % (months_remaining, scenario_one_amt)
        worksheet["A7"] = "Money to keep the account neutral: $%.2f" % scenario_two_amt
        worksheet["A8"] = "Money to keep the account growing: $%.2f" % scenario_three_amt
        worksheet["B2"] = "Month"
        worksheet["C2"] = "Money in Account Remaining"
        worksheet["E2"] = "Month"
        worksheet["F2"] = "Money in Account Remaining"
        worksheet["H2"] = "Month"
        worksheet["I2"] = "Money in Account"
        money_format = "$#,##0.00"

        for i in range(len(money_s1)):
            worksheet["B%d" % (i+3)] = i
            worksheet["C%d" % (i+3)] = money_s1[i]
            worksheet["C%d" % (i+3)].number_format = money_format
            worksheet["E%d" % (i+3)] = i
            worksheet["F%d" % (i+3)] = money_s2[i]
            worksheet["F%d" % (i+3)].number_format = money_format
            worksheet["H%d" % (i+3)] = i
            worksheet["I%d" % (i+3)] = money_s3[i]
            worksheet["I%d" % (i+3)].number_format = money_format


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
        

        page_info = []
        for row in worksheet.iter_rows(values_only=True):
            page_info.append(list(row))
        self.document.create_page(page_info)
        workbook.save(self.excel_file)
        print("Finished creating retirement documents.")
        return self.file_exists
    
        


def retirement_dur(document_or_file_exists=None):
    if isinstance(document_or_file_exists, ExcelDocument):
        calculator = RetirementDurationCalculator(document=document_or_file_exists)
    else:
        calculator = RetirementDurationCalculator(file_exists=document_or_file_exists)
    calculator.create_gui()
    return calculator.file_exists