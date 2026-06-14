import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd

class ExcelCleaner:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Data Cleaner")
        self.root.geometry("600x450")

        self.df = None

        tk.Label(root, text="Excel Data Cleaning Tool",
                 font=("Arial", 16, "bold")).pack(pady=10)

        tk.Button(root, text="Upload Excel File",
                  command=self.load_file,
                  width=25).pack(pady=5)

        self.file_label = tk.Label(root, text="No file selected")
        self.file_label.pack()

        tk.Label(root, text="Fill Missing Values With:").pack(pady=5)

        self.fill_value = tk.Entry(root, width=30)
        self.fill_value.pack()

        tk.Button(root, text="Remove Duplicates",
                  command=self.remove_duplicates,
                  width=25).pack(pady=5)

        tk.Button(root, text="Fill Missing Values",
                  command=self.fill_missing_values,
                  width=25).pack(pady=5)

        tk.Button(root, text="Drop Rows with Missing Values",
                  command=self.drop_missing_rows,
                  width=25).pack(pady=5)

        tk.Button(root, text="Show Data Summary",
                  command=self.show_summary,
                  width=25).pack(pady=5)

        tk.Button(root, text="Save Cleaned File",
                  command=self.save_file,
                  width=25).pack(pady=10)

        self.status = tk.Label(root, text="", fg="green")
        self.status.pack()

    def load_file(self):
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )

        if file_path:
            try:
                self.df = pd.read_excel(file_path)
                self.file_label.config(text=file_path)
                self.status.config(
                    text=f"Loaded {len(self.df)} rows and {len(self.df.columns)} columns"
                )
            except Exception as e:
                messagebox.showerror("Error", str(e))

    def remove_duplicates(self):
        if self.df is None:
            messagebox.showwarning("Warning", "Upload a file first")
            return

        before = len(self.df)
        self.df.drop_duplicates(inplace=True)
        after = len(self.df)

        self.status.config(
            text=f"Removed {before - after} duplicate rows"
        )

    def fill_missing_values(self):
        if self.df is None:
            messagebox.showwarning("Warning", "Upload a file first")
            return

        value = self.fill_value.get()

        if value == "":
            messagebox.showwarning(
                "Warning",
                "Enter a value to fill missing cells"
            )
            return

        self.df.fillna(value, inplace=True)

        self.status.config(text="Missing values filled")

    def drop_missing_rows(self):
        if self.df is None:
            messagebox.showwarning("Warning", "Upload a file first")
            return

        before = len(self.df)
        self.df.dropna(inplace=True)
        after = len(self.df)

        self.status.config(
            text=f"Dropped {before - after} rows containing missing values"
        )

    def show_summary(self):
        if self.df is None:
            messagebox.showwarning("Warning", "Upload a file first")
            return

        summary = (
            f"Rows: {self.df.shape[0]}\n"
            f"Columns: {self.df.shape[1]}\n"
            f"Missing Values: {self.df.isnull().sum().sum()}\n"
            f"Duplicate Rows: {self.df.duplicated().sum()}"
        )

        messagebox.showinfo("Data Summary", summary)

    def save_file(self):
        if self.df is None:
            messagebox.showwarning("Warning", "No data to save")
            return

        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )

        if save_path:
            try:
                self.df.to_excel(save_path, index=False)
                messagebox.showinfo(
                    "Success",
                    f"File saved successfully:\n{save_path}"
                )
            except Exception as e:
                messagebox.showerror("Error", str(e))

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelCleaner(root)
    root.mainloop()
