import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os

class ExcelProcessorGUI:
    """A simple GUI application to process Excel files."""
    def __init__(self, master):
        self.master = master
        master.title("Excel2Csv Processor")
        master.resizable(False, False)

        # Input file selection
        self.input_path = None
        tk.Label(master, text="Input .xlsx file:").grid(row=0, column=0, sticky="w", padx=5, pady=5)
        self.input_label = tk.Label(master, text="No file selected", anchor="w", width=50, relief="sunken")
        self.input_label.grid(row=0, column=1, padx=5, pady=5)
        tk.Button(master, text="Select file...", command=self.select_file).grid(row=0, column=2, padx=5, pady=5)

        # Column name entries
        tk.Label(master, text="Column 1 name:").grid(row=1, column=0, sticky="w", padx=5, pady=5)
        self.col1_entry = tk.Entry(master, width=30)
        self.col1_entry.grid(row=1, column=1, padx=5, pady=5, sticky="w")

        tk.Label(master, text="Column 2 name:").grid(row=2, column=0, sticky="w", padx=5, pady=5)
        self.col2_entry = tk.Entry(master, width=30)
        self.col2_entry.grid(row=2, column=1, padx=5, pady=5, sticky="w")

        # Process button
        tk.Button(master, text="Process and Save...", command=self.process_file, bg="#4CAF50", fg="white").grid(row=3, column=1, pady=10)

        # Status
        self.status_label = tk.Label(master, text="", anchor="w", fg="blue")
        self.status_label.grid(row=4, column=0, columnspan=3, sticky="we", padx=5, pady=5)

    def select_file(self):
        """Opens a file dialog to select an .xlsx file."""
        file_path = filedialog.askopenfilename(
            title="Select an Excel File",
            filetypes=(("Excel files", "*.xlsx"), ("All files", "*.*"))
        )
        if file_path:
            self.input_path = file_path
            self.input_label.config(text=os.path.basename(file_path))
            self.status_label.config(text="")
            messagebox.showinfo("File Selected", f"File '{os.path.basename(file_path)}' has been selected.")
        else:
            self.input_path = None
            self.input_label.config(text="No file selected")
            self.status_label.config(text="")

    def process_file(self):
        """Reads the selected file, processes the data, and saves to a new file."""
        if not self.input_path:
            messagebox.showerror("No file", "Please select an input .xlsx file first.")
            return

        col1_name = self.col1_entry.get().strip()
        col2_name = self.col2_entry.get().strip()
        if not col1_name or not col2_name:
            messagebox.showerror("Missing columns", "Please enter both column names.")
            return

        try:
            # Read Excel file, using `openpyxl` engine for .xlsx
            df = pd.read_excel(self.input_path, engine="openpyxl")
        except Exception as e:
            messagebox.showerror("Read error", f"Failed to read the Excel file:\n{e}")
            return

        # Check if the columns exist in the DataFrame
        if col1_name not in df.columns or col2_name not in df.columns:
            missing_cols = []
            if col1_name not in df.columns:
                missing_cols.append(col1_name)
            if col2_name not in df.columns:
                missing_cols.append(col2_name)
            messagebox.showerror("Column error", f"The following column(s) were not found: {', '.join(missing_cols)}")
            return

        # Try to import xlsx_csv_convert; if present prefer CSV output
        converter = None
        try:
            import xlsx_csv_convert  # module in the same package/file
            converter = xlsx_csv_convert
        except Exception:
            converter = None

        # Set save dialog defaults based on availability of converter
        if converter:
            def_ext = ".csv"
            filetypes = [("CSV files", "*.csv"), ("All files", "*.*")]
            title = "Save processed CSV file"
        else:
            def_ext = ".xlsx"
            filetypes = [("Excel files", "*.xlsx"), ("All files", "*.*")]
            title = "Save Processed Excel File"

        # Prompt user for save location
        save_path = filedialog.asksaveasfilename(
            defaultextension=def_ext,
            filetypes=filetypes,
            title=title,
            initialdir=os.path.dirname(self.input_path) if self.input_path else os.path.expanduser("~"),
            parent=self.master,
        )
        if not save_path:
            # User cancelled the save dialog
            return

        # If converter available, try to use it (it accepts out_path now)
        if converter:
            try:
                converter.process(self.input_path, [col1_name, col2_name], save_path)
                messagebox.showinfo("Success", f"Conversion completed. Saved to:\n{os.path.basename(save_path)}")
                self.status_label.config(text=f"Saved to: {os.path.basename(save_path)}")
                return
            except Exception as e:
                # Show warning and fall back to Excel write
                messagebox.showwarning("Converter error", f"xlsx_csv_convert failed:\n{e}\nFalling back to save as .xlsx")
                # proceed to fallback

        # Fallback: save the DataFrame as .xlsx
        try:
            df.to_excel(save_path, index=False, engine="openpyxl")
        except Exception as e:
            messagebox.showerror("Save error", f"Failed to save the file:\n{e}")
            return

        messagebox.showinfo("Success", f"File processed and saved to:\n{os.path.basename(save_path)}")
        self.status_label.config(text=f"Saved to: {os.path.basename(save_path)}")

def main():
    """Main function to run the application."""
    root = tk.Tk()
    app = ExcelProcessorGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()
