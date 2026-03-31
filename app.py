import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook, Workbook
import os

class ExpenseApp:
    def __init__(self, root):
        self.root = root
        self.root.title("BUTARAMA Expense Management System")
        self.root.geometry("600x450")

        self.excel_file = "BUTARAMA 2025 ACCOUNTS.xlsx"
        self.sheet_name = "TB WORKING 2025"

        self.months = ["APRIL", "MAY", "JUNE", "JULY", "AUGUST", "SEPTEMBER",
                       "OCTOBER", "NOVEMBER", "DECEMBER", "JANUARY", "FEBRUARY", "MARCH"]

        self.sources = ["Bank", "Cash"]

        self.categories = self.load_categories_from_excel()
        if not self.categories:
            self.categories = [
                "Pesa ya kununulia pamba",
                "Pesa rudishwa",
                "Ushuru wa chama",
                "Usafirishaji",
                "Posho mahsibu",
                "Mkutano mkuu",
                "Kushindiria Magunia",
                "Kupakia",
                "Posho wajumbe",
                "Kulipa walinzi stoo",
                "Kununua mchanga",
                "Kufuli",
                "Vitabu"
            ]

        main_frame = ttk.Frame(root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)

        ttk.Label(main_frame, text="BUTARAMA 2025 Expense Entry",
                  font=("Arial", 16, "bold")).pack(pady=10)

        input_frame = ttk.LabelFrame(main_frame, text="Enter Expense Details", padding=15)
        input_frame.pack(fill=tk.BOTH, expand=True, pady=10)

        ttk.Label(input_frame, text="Amount:").grid(row=0, column=0, sticky=tk.W)
        self.amount = ttk.Entry(input_frame, width=40)
        self.amount.grid(row=0, column=1, pady=5)

        ttk.Label(input_frame, text="Category:").grid(row=1, column=0, sticky=tk.W)
        self.category_var = tk.StringVar()
        self.category_combo = ttk.Combobox(input_frame, textvariable=self.category_var,
                                           values=self.categories, width=37)
        self.category_combo.grid(row=1, column=1, pady=5)
        self.category_combo.current(0)

        ttk.Label(input_frame, text="Source:").grid(row=2, column=0, sticky=tk.W)
        self.source_var = tk.StringVar(value="Bank")
        self.source_combo = ttk.Combobox(input_frame, textvariable=self.source_var,
                                         values=self.sources, width=37, state="readonly")
        self.source_combo.grid(row=2, column=1, pady=5)

        ttk.Label(input_frame, text="Month:").grid(row=3, column=0, sticky=tk.W)
        self.month_var = tk.StringVar(value="APRIL")
        self.month_combo = ttk.Combobox(input_frame, textvariable=self.month_var,
                                        values=self.months, width=37, state="readonly")
        self.month_combo.grid(row=3, column=1, pady=5)

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(pady=10)

        ttk.Button(btn_frame, text="Save to Excel", command=self.save_expense).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Open Excel", command=self.open_excel).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Clear", command=self.clear_fields).pack(side=tk.LEFT, padx=5)

        self.status = ttk.Label(main_frame, text="Ready", relief=tk.SUNKEN)
        self.status.pack(fill=tk.X, pady=5)

    def ensure_template_layout(self, ws):
        # Row 2 formulas linking to Sheet1 row 8 (adjust row numbers if needed)
        start_col = 3  # Column C
        sheet1_start_col = 5  # Column E on Sheet1

        for i, m in enumerate(self.months):
            ws.cell(row=2, column=start_col + i).value = f"=Sheet1!{chr(64 + sheet1_start_col + i)}8"
            ws.cell(row=3, column=start_col + i).value = m

        ws["A3"] = "MAELEZO"
        ws["A5"] = "NMB BANK"
        ws["B5"] = "DR"
        ws["B6"] = "CR"
        ws["A7"] = "TASLIM"
        ws["B7"] = "DR"
        ws["B8"] = "CR"

    def load_categories_from_excel(self):
        if not os.path.exists(self.excel_file):
            return []

        wb = load_workbook(self.excel_file)
        ws = wb[self.sheet_name]

        cats = []
        for row in range(11, ws.max_row + 1):
            val = ws[f"A{row}"].value
            if val:
                cats.append(val)
        return cats

    def save_expense(self):
        try:
            amount = float(self.amount.get())
            category = self.category_var.get()
            month = self.month_var.get()

            if not os.path.exists(self.excel_file):
                wb = Workbook()
                ws = wb.active
                ws.title = self.sheet_name
                self.ensure_template_layout(ws)
                wb.save(self.excel_file)

            wb = load_workbook(self.excel_file)
            ws = wb[self.sheet_name]
            self.ensure_template_layout(ws)

            row = None
            for r in range(11, ws.max_row + 1):
                if ws[f"A{r}"].value == category:
                    row = r
                    break

            if row is None:
                row = ws.max_row + 1
                ws[f"A{row}"] = category

            col = None
            for c in range(3, 15):
                if ws.cell(row=3, column=c).value == month:
                    col = c
                    break

            ws.cell(row=row, column=col).value = amount
            wb.save(self.excel_file)

            self.status.config(text="Saved successfully")
            messagebox.showinfo("Success", "Saved to Excel!")
            self.amount.delete(0, tk.END)

        except Exception as e:
            messagebox.showerror("Error", f"Invalid input or Excel file open\n\n{e}")

    def open_excel(self):
        os.startfile(self.excel_file)

    def clear_fields(self):
        self.amount.delete(0, tk.END)
        self.category_combo.current(0)
        self.source_var.set("Bank")
        self.month_var.set("APRIL")

if __name__ == "__main__":
    root = tk.Tk()
    app = ExpenseApp(root)
    root.mainloop()