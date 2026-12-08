import tkinter as tk
from tkinter import messagebox

import openpyxl
from openpyxl import Workbook

import app_help
from excel_doc import ExcelDocument


class AppreciateDepreciateCalculator:
    def __init__(self, file_exists = False, document=None):
        self.document = document if document is not None else ExcelDocument()
        self.file_exists = file_exists
        self.excel_file = "InterestCalculation.xlsx"
        self.initial_value = 0.0
        self.is_growing = False
        self.freq = "yearly"
        self.apr_dpr_rate = 0.0
        self.asset_name = ""
    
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
    
    def create_gui(self):
        window = tk.Toplevel()
        self.window = window
        window.title("Appreciation/Depreciation Calculator")
        window.geometry("460x520")
        window.resizable(False, False)

        header = tk.Label(
            window,
            text="Appreciation and Depreciation Calculator",
            font=("Segoe UI", 16, "bold"),
            wraplength=420,
            justify="center",
            pady=12,
        )
        header.pack()

        instructions = tk.Label(
            window,
            text="Type in an item name, the current value, whether or not it is growing in value, and the yearly rate of growth.",
            font=("Segoe UI", 10),
            wraplength=420,
            justify="center",
        )
        instructions.pack(pady=(0, 10))

        apr_frame = tk.Frame(window)
        apr_frame.pack(padx=20, pady=8, fill="x")

        asset_label = tk.Label(apr_frame, text="Asset Name:", anchor="w")
        asset_label.grid(row=0, column=0, sticky="w", pady=6)
        asset_label.bind("<Button-1>", lambda event: app_help.get_help("Appreciation", 1))
        self.item_entry = tk.Entry(apr_frame, width=28)
        self.item_entry.grid(row=0, column=1, pady=6)

        value_label = tk.Label(apr_frame, text="Current Value:", anchor="w")
        value_label.grid(row=1, column=0, sticky="w", pady=6)
        value_label.bind("<Button-1>", lambda event: app_help.get_help("Appreciation", 2))
        self.value_entry = tk.Entry(apr_frame, width=28)
        self.value_entry.grid(row=1, column=1, pady=6)

        self.pay_freq_var = tk.StringVar(value="increasing")
        direction_label = tk.Label(apr_frame, text="Appreciating or Depreciating", anchor="w")
        direction_label.grid(row=2, column=0, sticky="w", pady=6)
        direction_label.bind("<Button-1>", lambda event: app_help.get_help("Appreciation", 3))
        inc_dec_frame = tk.Frame(apr_frame)
        inc_dec_frame.grid(row=2, column=1, columnspan=5, sticky="w", pady=6)
        tk.Radiobutton(inc_dec_frame, text="Apr", variable=self.pay_freq_var, value="increasing").pack(side="left", padx=(0, 12))
        tk.Radiobutton(inc_dec_frame, text="Dpr", variable=self.pay_freq_var, value="decreasing").pack(side="left", padx=(0, 12))

        growth_label = tk.Label(apr_frame, text="Yearly Growth (%):", anchor="w")
        growth_label.grid(row=3, column=0, sticky="w", pady=6)
        growth_label.bind("<Button-1>", lambda event: app_help.get_help("Appreciation", 4))
        self.value_entry = tk.Entry(apr_frame, width=28)
        self.value_entry.grid(row=3, column=1, pady=6)

        self.period_var = tk.StringVar(value="yearly")
        frequency_label = tk.Label(apr_frame, text="Frequency of Calculation", anchor="w")
        frequency_label.grid(row=4, column=0, sticky="w", pady=6)
        frequency_label.bind("<Button-1>", lambda event: app_help.get_help("Appreciation", 5))
        period_frame = tk.Frame(apr_frame)
        period_frame.grid(row=4, column=1, columnspan=5, sticky="w", pady=6)
        tk.Radiobutton(period_frame, text="Year", variable=self.pay_freq_var, value="yearly").pack(side="left", padx=(0, 12))
        tk.Radiobutton(period_frame, text="Month", variable=self.pay_freq_var, value="monthly").pack(side="left", padx=(0, 12))

        self.result_label = tk.Label(window, text="", font=("Segoe UI", 10), fg="green", wraplength=420, justify="center")
        self.result_label.pack(pady=(8, 0))

        button_frame = tk.Frame(window)
        button_frame.pack(pady=16)

        calculate_button = tk.Button(button_frame, text="Calculate", width=16, command=self.on_calculate)
        calculate_button.grid(row=0, column=0, padx=6)
        calculate_button.bind("<Button-1>", lambda event: app_help.get_help("Appreciation", 6))
        tk.Button(button_frame, text="Help", width=16, command=self.get_help).grid(row=0, column=1, padx=6)
        tk.Button(button_frame, text="Quit", width=16, command=self.on_close).grid(row=0, column=2, padx=6)

        window.protocol("WM_DELETE_WINDOW", self.on_close)
        window.grab_set()
        window.mainloop()

    def on_close(self):
        app_help.deactivate_help()
        self.window.destroy()

    def get_help(self):
        if app_help.activate_help():
            self.result_label.config(text="In Help Mode")
        else:
            self.result_label.config(text="")

    def on_calculate(self):
        try:
            initial = self.parse_float(self.item_entry.get())
            growth = self.parse_float(self.value_entry.get())
        except:
            messagebox.showerror("Input error", "Please enter valid numeric values for all fields.")
            return

        if initial <= 0.0:
            messagebox.showerror("Input error", "Initial value must be positive.")
            return

        if growth < 0.0:
            messagebox.showerror("Input error", "Growth must be positive.")
            return

        if growth == 0.0:
            messagebox.showerror("Input error", "If the growth is 0, the item is constant.")
            return

        if(self.pay_freq_var.get() == "decreasing"):
            self.is_growing = False
            growth = -growth
        else:
            self.is_growing = True

        if(growth < -100.0):
            messagebox.showerror("Input error", "Value cannot depreciate more than its original value")
            return

        self.initial_value = initial
        self.apr_dpr_rate = growth
        self.asset_name = self.item_entry.get()
        self.freq = self.period_var.get()

        self.file_exists = self.generate_apr_document()
        self.result_label.config(text="Results saved to InterestCalculation.xlsx")
        messagebox.showinfo("Apr/Dpr document complete", "Apr/Dpr saved to InterestCalculation.xlsx.")

    
    def generate_apr_document(self):
        value_set = []
        interest = self.apr_dpr_rate
        if(self.freq == "monthly"):
            interest /= 12.0

        value_set.append(self.initial_value)
        current_value = self.initial_value
        if(self.freq == "yearly"):
            for i in range(20):
                current_value = current_value * (1.0 + self.apr_dpr_rate / 100.0)
                value_set.append(current_value)
        elif(self.freq == "monthly"):
            for i in range(120):
                current_value = current_value * (1.0 + self.apr_dpr_rate / 100.0)
                value_set.append(current_value)

        worksheet = None
        workbook = None
        
        if(not self.file_exists):
            workbook = Workbook()
            worksheet = workbook.active
            self.file_exists = True
        else:
            workbook = openpyxl.load_workbook(self.excel_file)
            worksheet = workbook.create_sheet()

        if self.is_growing:
            worksheet.title = "Appreciation %d" % self.initial_value
            worksheet["A1"] = "Appreciation of Asset"
            worksheet["A3"] = "Appreciation Rate: %.2f" % self.apr_dpr_rate
        else:
            worksheet.title = "Depreciation %d" % self.initial_value
            worksheet["A1"] = "Depreciation of Asset"
            worksheet["A3"] = "Depreciation Rate: %.2f" % self.apr_dpr_rate

        worksheet["A2"] = "Starting value: $%.2f" % self.initial_value
        worksheet["A4"] = "Frequency rating: %s" % self.freq

        worksheet["B1"] = "Month"
        worksheet["C1"] = "Asset Value"

        for i in range(len(value_set)):
            worksheet["B%d" % (i+2)] = i
            worksheet["C%d" % (i+2)] = value_set[i]
        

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
        print("Finished creating apr/dpr documents.")
        return self.file_exists
    


def increase_decrease(document_or_file_exists=None):
    if isinstance(document_or_file_exists, ExcelDocument):
        calculator = AppreciateDepreciateCalculator(document=document_or_file_exists)
    else:
        calculator = AppreciateDepreciateCalculator(file_exists=document_or_file_exists)
    calculator.create_gui()
    return calculator.file_exists