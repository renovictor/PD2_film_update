import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
import os
import threading
from datetime import datetime

class ExcelFilmUpdateApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Film Data Update Tool")
        self.root.geometry("800x700")
        self.root.resizable(True, True)
        
        self.source_file = None
        self.dest_file = None
        
        # Create GUI elements
        self.create_widgets()
        
    def create_widgets(self):
        """Create all GUI elements"""
        # Frame for file selection
        file_frame = tk.LabelFrame(self.root, text="File Selection", font=("Arial", 10, "bold"), padx=10, pady=10)
        file_frame.pack(fill=tk.X, padx=10, pady=10)
        
        # Source file selection
        source_frame = tk.Frame(file_frame)
        source_frame.pack(fill=tk.X, pady=5)
        tk.Label(source_frame, text="Source File:", width=15, anchor="w").pack(side=tk.LEFT)
        self.source_label = tk.Label(source_frame, text="Not selected", fg="red", anchor="w")
        self.source_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        tk.Button(source_frame, text="Browse", command=self.select_source_file, width=15).pack(side=tk.RIGHT)
        
        # Destination file selection
        dest_frame = tk.Frame(file_frame)
        dest_frame.pack(fill=tk.X, pady=5)
        tk.Label(dest_frame, text="Destination File:", width=15, anchor="w").pack(side=tk.LEFT)
        self.dest_label = tk.Label(dest_frame, text="Not selected", fg="red", anchor="w")
        self.dest_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        tk.Button(dest_frame, text="Browse", command=self.select_dest_file, width=15).pack(side=tk.RIGHT)
        
        # Frame for action buttons
        actions_frame = tk.LabelFrame(self.root, text="Actions", font=("Arial", 10, "bold"), padx=10, pady=10)
        actions_frame.pack(fill=tk.X, padx=10, pady=10)
        
        actions_inner = tk.Frame(actions_frame)
        actions_inner.pack(fill=tk.X)
        tk.Button(actions_inner, text="Film Data Update", command=self.film_data_update, 
                 bg="green", fg="white", font=("Arial", 10, "bold"), width=20).pack(side=tk.LEFT, padx=5)
        tk.Button(actions_inner, text="Clear Status", command=self.clear_status, width=20).pack(side=tk.LEFT, padx=5)
        tk.Button(actions_inner, text="Exit", command=self.exit_app, 
                 bg="red", fg="white", font=("Arial", 10, "bold"), width=20).pack(side=tk.LEFT, padx=5)
        
        # Frame for status
        status_frame = tk.LabelFrame(self.root, text="Status", font=("Arial", 10, "bold"), padx=10, pady=10)
        status_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.status_text = scrolledtext.ScrolledText(status_frame, height=20, width=80, wrap=tk.WORD)
        self.status_text.pack(fill=tk.BOTH, expand=True)
        
        self.log_status("Application started. Please select source and destination files.")
        
    def select_source_file(self):
        """Open file dialog to select source file"""
        file_path = filedialog.askopenfilename(
            title="Select Source Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")],
            initialdir="C:\\Users\\vhuang01\\PycharmProjects\\PD2_film_update"
        )
        if file_path:
            self.source_file = file_path
            self.source_label.config(text=Path(file_path).name, fg="green")
            self.log_status(f"✓ Source file selected: {Path(file_path).name}")
            
    def select_dest_file(self):
        """Open file dialog to select destination file"""
        file_path = filedialog.askopenfilename(
            title="Select Destination Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")],
            initialdir="C:\\Users\\vhuang01\\PycharmProjects\\PD2_film_update"
        )
        if file_path:
            self.dest_file = file_path
            self.dest_label.config(text=Path(file_path).name, fg="green")
            self.log_status(f"✓ Destination file selected: {Path(file_path).name}")
            
    def log_status(self, message):
        """Log status message to the text box"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.status_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.status_text.see(tk.END)
        self.root.update()
        
    def clear_status(self):
        """Clear status text box"""
        self.status_text.delete(1.0, tk.END)
        self.log_status("Status cleared.")
        
    def exit_app(self):
        """Exit the application"""
        if messagebox.askyesno("Exit", "Are you sure you want to exit?"):
            self.root.quit()
        
    def film_data_update(self):
        """Execute film data update action"""
        if not self.source_file or not self.dest_file:
            messagebox.showerror("Error", "Please select both source and destination files.")
            return
            
        # Run in separate thread to prevent GUI freezing
        thread = threading.Thread(target=self._perform_film_update)
        thread.start()
        
    def _perform_film_update(self):
        """Perform the actual film data update"""
        try:
            self.log_status("=" * 60)
            self.log_status("Starting Film Data Update...")
            self.log_status(f"Source: {Path(self.source_file).name}")
            self.log_status(f"Destination: {Path(self.dest_file).name}")
            
            # Load source workbook with data_only to get calculated values
            self.log_status("Loading source file...")
            source_wb_values = openpyxl.load_workbook(self.source_file, data_only=True)
            
            # Check if THK sheet exists in source
            if "THK" not in source_wb_values.sheetnames:
                self.log_status("✗ ERROR: 'THK' sheet not found in source file")
                self.log_status(f"Available sheets: {', '.join(source_wb_values.sheetnames)}")
                source_wb_values.close()
                return
                
            thk_values = source_wb_values["THK"]
            self.log_status(f"✓ Found THK sheet")
            
            # Load source again to find the NO column location (we need formulas to search)
            self.log_status("Scanning for NO column...")
            source_wb = openpyxl.load_workbook(self.source_file)
            thk_sheet = source_wb["THK"]
            
            # Find the "NO" column (run ID column)
            no_col = None
            no_row = None
            # Search for "NO" in the sheet (check first 20 rows and all columns)
            for row in thk_sheet.iter_rows(min_row=1, max_row=20):
                for cell in row:
                    if cell.value and str(cell.value).strip().upper() == "NO":
                        no_col = cell.column
                        no_row = cell.row
                        self.log_status(f"✓ Found 'NO' column at {get_column_letter(no_col)}{no_row}")
                        break
                if no_col:
                    break
                        
            source_wb.close()  # Close the non-data_only workbook now
            
            if not no_col:
                self.log_status("✗ ERROR: 'NO' column not found in THK sheet")
                source_wb_values.close()
                return
                
            # Extract run IDs from the data_only workbook
            run_ids = {}
            start_row = no_row + 1  # Start from the row after the NO header
            for row in thk_values.iter_rows(min_row=start_row, max_row=100):  # Limit to 100 rows for safety
                no_cell = row[no_col - 1]  # Column index is 0-based in tuple
                if no_cell.value:
                    try:
                        run_id = int(no_cell.value)
                        row_num = no_cell.row
                        run_ids[run_id] = row_num
                    except ValueError:
                        pass
                else:
                    # Stop when we hit an empty cell
                    break
                        
            if not run_ids:
                self.log_status("✗ ERROR: No run IDs found in THK sheet")
                source_wb_values.close()
                return
                
            self.log_status(f"✓ Found {len(run_ids)} run IDs: {sorted(run_ids.keys())}")
            
            # Load destination workbook - MINIMAL LOADING
            self.log_status("Loading destination file...")
            dest_wb = openpyxl.load_workbook(self.dest_file)
            
            # Check if F1 Aleris sheet exists
            if "F1 Aleris" not in dest_wb.sheetnames:
                self.log_status(f"✗ ERROR: 'F1 Aleris' sheet not found in destination file")
                self.log_status(f"Available sheets: {', '.join(dest_wb.sheetnames)}")
                dest_wb.close()
                source_wb_values.close()
                return
                
            f1_sheet = dest_wb["F1 Aleris"]
            self.log_status(f"✓ Found 'F1 Aleris' sheet")
            
            # Copy data for each run ID with minimal file modifications
            source_start_col = "E"
            dest_start_col = "HI"
            max_runs = 4  # Limit to 4 runs to avoid overwriting other data
            
            sorted_runs = sorted(run_ids.keys())
            if len(sorted_runs) > max_runs:
                self.log_status(f"⚠ WARNING: Found {len(sorted_runs)} run IDs, but only processing first {max_runs}")
                self.log_status(f"  Runs being processed: {sorted_runs[:max_runs]}")
                self.log_status(f"  Runs being skipped: {sorted_runs[max_runs:]}")
                sorted_runs = sorted_runs[:max_runs]

            copy_count = 0
            for idx, run_id in enumerate(sorted_runs):
                row_num = run_ids[run_id]
                self.log_status(f"\nProcessing Run ID {run_id} (source row {row_num})...")

                # Determine source and destination column letters based on index
                src_col = get_column_letter(column_index_from_string(source_start_col) + idx)
                dest_col = get_column_letter(column_index_from_string(dest_start_col) + idx)
                self.log_status(f"  Mapping source {src_col}7:{src_col}55 -> destination {dest_col}3:{dest_col}51")

                # Copy rows 7..55 from source column to rows 3..51 in destination column
                try:
                    cells_copied = 0
                    for i, src_row in enumerate(range(7, 56)):  # 7 to 55 inclusive
                        # Read value-only from the data_only workbook
                        src_cell = thk_values[f"{src_col}{src_row}"]
                        dest_row = 3 + i  # map 7->3, 8->4, ..., 55->51
                        dest_cell = f1_sheet[f"{dest_col}{dest_row}"]
                        
                        # Only write if source has a value
                        if src_cell.value is not None:
                            dest_cell.value = src_cell.value
                            cells_copied += 1

                    self.log_status(f"  ✓ Copied {cells_copied} cells for Run ID {run_id} to column {dest_col}")
                    copy_count += cells_copied

                except Exception as e:
                    self.log_status(f"  ✗ Error copying data for Run ID {run_id}: {str(e)}")
                    
            # Close source workbooks first
            source_wb_values.close()
            
            # Save destination file - use minimal parameters to avoid corruption
            self.log_status("\nSaving destination file...")
            try:
                dest_wb.save(self.dest_file)
                self.log_status("✓ Destination file saved successfully")
                self.log_status(f"  Total cells copied: {copy_count}")
            except Exception as save_error:
                self.log_status(f"✗ Error saving file: {str(save_error)}")
                raise
            finally:
                try:
                    dest_wb.close()
                except:
                    pass
            
            self.log_status("=" * 60)
            self.log_status("✓ Film Data Update COMPLETED SUCCESSFULLY")
            messagebox.showinfo("Success", "Film Data Update completed successfully!")
            
        except Exception as e:
            self.log_status(f"✗ FATAL ERROR: {str(e)}")
            messagebox.showerror("Error", f"An error occurred:\n{str(e)}")

def main():
    root = tk.Tk()
    app = ExcelFilmUpdateApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()

