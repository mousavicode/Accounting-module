# -*- coding: utf-8 -*-
"""
ماژول حسابداری ساده با رابط گرافیکی (Tkinter)
----------------------------------------------
منطق محاسبات:
    درصد مالیات   = محاسبه خودکار توسط تابع calculate_tax_percent() (قابل تغییر)
    مالیات (مبلغ) = قیمت فروش * (درصد مالیات / 100)
    سود (مبلغ)    = قیمت فروش - قیمت خرید - مالیات
    درصد سود      = (سود / قیمت خرید) * 100
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill


# ==========================================================================
# فرمول محاسبه‌ی درصد مالیات
# هر وقت خواستی فرمول رو عوض کنی، فقط همین تابع رو ویرایش کن.
# ورودی‌ها: قیمت خرید (buy_price) و قیمت فروش (sell_price)
# خروجی: درصد مالیات (عدد، مثلاً 9 یعنی 9%)
# ==========================================================================
def calculate_tax_percent(buy_price, sell_price):
    """
    فرمول پیش‌فرض (فعلی):
        نرخ ثابت مالیات بر ارزش‌افزوده = 9٪ از قیمت فروش
    این فقط یک مقدار پیش‌فرض ساده‌ست. هر فرمول دیگه‌ای که مدنظرته رو بگو
    تا جایگزین همین تابع کنم (مثلاً وابسته به سود، پلکانی، یا بر اساس خرید).
    """
    return 9.0


class HesabdariApp:
    def __init__(self, root):
        self.root = root
        self.root.title("ماژول حسابداری")
        self.root.geometry("650x500")

        self.item_rows = []   # لیست دیکشنری‌های Entry برای هر کالا
        self.rows_frame = None

        self.build_start_screen()

    # ---------- صفحه اول: گرفتن تعداد کالا ----------
    def build_start_screen(self):
        self.clear_window()

        frame = tk.Frame(self.root, padx=20, pady=20)
        frame.pack(expand=True)

        tk.Label(frame, text="تعداد کالاها را وارد کنید:",
                 font=("Tahoma", 12)).grid(row=0, column=0, padx=5, pady=10)

        self.count_entry = tk.Entry(frame, font=("Tahoma", 12), width=10, justify="center")
        self.count_entry.grid(row=0, column=1, padx=5, pady=10)

        tk.Button(frame, text="ادامه", font=("Tahoma", 11),
                  command=self.build_items_screen, bg="#4CAF50", fg="white",
                  width=12).grid(row=1, column=0, columnspan=2, pady=15)

    # ---------- صفحه دوم: گرفتن اطلاعات هر کالا ----------
    def build_items_screen(self):
        try:
            count = int(self.count_entry.get())
            if count <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("خطا", "لطفاً یک عدد صحیح مثبت وارد کنید.")
            return

        self.clear_window()
        self.item_rows = []

        # فریم قابل اسکرول
        container = tk.Frame(self.root)
        container.pack(fill="both", expand=True, padx=10, pady=10)

        canvas = tk.Canvas(container)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        self.rows_frame = tk.Frame(canvas)

        self.rows_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=self.rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # هدر جدول
        headers = ["نام کالا", "قیمت خرید", "قیمت فروش", "تعداد فروش روزانه"]
        for col, h in enumerate(headers):
            tk.Label(self.rows_frame, text=h, font=("Tahoma", 10, "bold"),
                     bg="#ddd", width=15).grid(row=0, column=col, padx=3, pady=3)

        # ردیف برای هر کالا
        for i in range(count):
            name_e = tk.Entry(self.rows_frame, width=15)
            buy_e = tk.Entry(self.rows_frame, width=15)
            sell_e = tk.Entry(self.rows_frame, width=15)
            qty_e = tk.Entry(self.rows_frame, width=15)

            name_e.insert(0, f"کالا {i+1}")
            qty_e.insert(0, "1")

            name_e.grid(row=i+1, column=0, padx=3, pady=3)
            buy_e.grid(row=i+1, column=1, padx=3, pady=3)
            sell_e.grid(row=i+1, column=2, padx=3, pady=3)
            qty_e.grid(row=i+1, column=3, padx=3, pady=3)

            self.item_rows.append({
                "name": name_e,
                "buy": buy_e,
                "sell": sell_e,
                "qty": qty_e
            })

        # دکمه‌های پایین صفحه
        btn_frame = tk.Frame(self.root, pady=10)
        btn_frame.pack(fill="x")

        tk.Button(btn_frame, text="بازگشت", font=("Tahoma", 11),
                  command=self.build_start_screen, width=12).pack(side="right", padx=20)

        tk.Button(btn_frame, text="محاسبه", font=("Tahoma", 11), bg="#2196F3", fg="white",
                  command=self.calculate, width=12).pack(side="right", padx=5)

    # ---------- محاسبه و نمایش نتایج ----------
    def calculate(self):
        results = []
        try:
            for row in self.item_rows:
                name = row["name"].get().strip() or "بدون نام"
                buy = float(row["buy"].get())
                sell = float(row["sell"].get())
                qty = float(row["qty"].get())

                if buy <= 0:
                    raise ValueError(f"قیمت خرید کالای '{name}' باید بزرگ‌تر از صفر باشد.")
                if qty < 0:
                    raise ValueError(f"تعداد فروش کالای '{name}' نمی‌تواند منفی باشد.")

                tax_percent = calculate_tax_percent(buy, sell)

                # مقادیر واحد (برای یک عدد کالا)
                tax_amount_unit = sell * (tax_percent / 100)
                profit_amount_unit = sell - buy - tax_amount_unit
                profit_percent = (profit_amount_unit / buy) * 100

                # مقادیر کل بر اساس تعداد فروش روزانه
                revenue_total = sell * qty
                tax_amount_total = tax_amount_unit * qty
                profit_amount_total = profit_amount_unit * qty

                results.append({
                    "name": name,
                    "buy": buy,
                    "sell": sell,
                    "qty": qty,
                    "revenue_total": revenue_total,
                    "tax_percent": tax_percent,
                    "tax_amount_total": tax_amount_total,
                    "profit_amount_total": profit_amount_total,
                    "profit_percent": profit_percent
                })
        except ValueError as e:
            msg = str(e) if str(e) and "could not convert" not in str(e) else \
                "لطفاً همه‌ی مقادیر را به صورت عدد صحیح وارد کنید."
            messagebox.showerror("خطای ورودی", msg)
            return

        self.show_results(results)

    # ---------- صفحه سوم: نمایش نتایج ----------
    def show_results(self, results):
        self.clear_window()
        self.last_results = results   # برای استفاده در خروجی اکسل نگه می‌داریم

        frame = tk.Frame(self.root, padx=10, pady=10)
        frame.pack(fill="both", expand=True)

        tk.Label(frame, text="نتایج محاسبات", font=("Tahoma", 14, "bold")).pack(pady=(0, 10))

        columns = ("name", "buy", "sell", "qty", "revenue_total", "tax_amount_total", "profit_amount_total", "profit_percent")
        tree = ttk.Treeview(frame, columns=columns, show="headings", height=10)

        headers = {
            "name": "نام کالا",
            "buy": "قیمت خرید",
            "sell": "قیمت فروش",
            "qty": "تعداد فروش",
            "revenue_total": "درآمد کل",
            "tax_amount_total": "مالیات کل",
            "profit_amount_total": "سود کل",
            "profit_percent": "درصد سود"
        }
        for col in columns:
            tree.heading(col, text=headers[col])
            tree.column(col, anchor="center", width=100)

        total_buy = total_revenue = total_tax = total_profit = 0

        for r in results:
            tree.insert("", "end", values=(
                r["name"],
                f'{r["buy"]:,.0f}',
                f'{r["sell"]:,.0f}',
                f'{r["qty"]:,.0f}',
                f'{r["revenue_total"]:,.0f}',
                f'{r["tax_amount_total"]:,.0f}',
                f'{r["profit_amount_total"]:,.0f}',
                f'{r["profit_percent"]:.2f}%'
            ))
            total_buy += r["buy"] * r["qty"]
            total_revenue += r["revenue_total"]
            total_tax += r["tax_amount_total"]
            total_profit += r["profit_amount_total"]

        tree.pack(fill="both", expand=True)

        # جمع کل
        total_profit_percent = (total_profit / total_buy * 100) if total_buy else 0

        summary = tk.Frame(frame, pady=10)
        summary.pack(fill="x")

        summary_text = (
            f"جمع کل درآمد روزانه: {total_revenue:,.0f}   |   "
            f"جمع کل مالیات: {total_tax:,.0f}\n"
            f"جمع کل سود روزانه: {total_profit:,.0f}   |   "
            f"درصد سود کل: {total_profit_percent:.2f}%"
        )
        tk.Label(summary, text=summary_text, font=("Tahoma", 11, "bold"),
                 fg="#1a5d1a", justify="center").pack()

        btn_frame = tk.Frame(self.root, pady=10)
        btn_frame.pack(fill="x")
        tk.Button(btn_frame, text="محاسبه جدید", font=("Tahoma", 11), bg="#4CAF50", fg="white",
                  command=self.build_start_screen, width=15).pack(side="left", padx=(20, 5))
        tk.Button(btn_frame, text="خروجی اکسل", font=("Tahoma", 11), bg="#217346", fg="white",
                  command=self.export_to_excel, width=15).pack(side="left", padx=5)

    # ---------- خروجی گرفتن به فایل اکسل ----------
    def export_to_excel(self):
        if not getattr(self, "last_results", None):
            messagebox.showerror("خطا", "نتیجه‌ای برای خروجی گرفتن وجود ندارد.")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")],
            title="ذخیره فایل اکسل",
            initialfile="گزارش_حسابداری.xlsx"
        )
        if not file_path:   # کاربر انصراف داد
            return

        wb = Workbook()
        ws = wb.active
        ws.title = "گزارش حسابداری"

        headers = ["نام کالا", "قیمت خرید", "قیمت فروش", "تعداد فروش",
                   "درآمد کل", "مالیات کل", "سود کل", "درصد سود"]
        ws.append(headers)

        # استایل هدر
        header_fill = PatternFill(start_color="217346", end_color="217346", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        total_revenue = total_tax = total_profit = 0

        for r in self.last_results:
            ws.append([
                r["name"],
                r["buy"],
                r["sell"],
                r["qty"],
                r["revenue_total"],
                r["tax_amount_total"],
                r["profit_amount_total"],
                round(r["profit_percent"], 2)
            ])
            total_revenue += r["revenue_total"]
            total_tax += r["tax_amount_total"]
            total_profit += r["profit_amount_total"]

        # ردیف جمع کل
        ws.append([])
        total_row = ["جمع کل", "", "", "", total_revenue, total_tax, total_profit, ""]
        ws.append(total_row)
        for cell in ws[ws.max_row]:
            cell.font = Font(bold=True)

        # عریض کردن خودکار ستون‌ها
        for col_cells in ws.columns:
            length = max(len(str(cell.value)) if cell.value is not None else 0 for cell in col_cells)
            ws.column_dimensions[col_cells[0].column_letter].width = length + 4

        try:
            wb.save(file_path)
            messagebox.showinfo("موفق", f"فایل اکسل با موفقیت ذخیره شد:\n{file_path}")
        except PermissionError:
            messagebox.showerror("خطا", "فایل قابل ذخیره نیست (شاید بازه). فایل رو ببند و دوباره امتحان کن.")

    # ---------- ابزار کمکی ----------
    def clear_window(self):
        for widget in self.root.winfo_children():
            widget.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    app = HesabdariApp(root)
    root.mainloop()