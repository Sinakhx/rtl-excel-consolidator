import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import openpyxl
import os
from tkinterdnd2 import DND_FILES, TkinterDnD
import threading
from datetime import datetime, time

class ExcelConsolidatorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Sheets Consolidator - تجمیع‌کننده صفحات اکسل")
        self.root.geometry("600x400")
        self.root.configure(bg='#f0f0f0')
        
        # Make window resizable
        self.root.resizable(True, True)
        
        # Create main frame
        main_frame = ttk.Frame(root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configure grid weights
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        
        # Title
        title_label = ttk.Label(main_frame, text="Excel Sheets Consolidator", 
                               font=('Arial', 16, 'bold'))
        title_label.grid(row=0, column=0, pady=(0, 10))
        
        subtitle_label = ttk.Label(main_frame, text="تجمیع‌کننده صفحات اکسل", 
                                  font=('Arial', 12))
        subtitle_label.grid(row=1, column=0, pady=(0, 20))
        
        # Drag and drop area
        self.drop_frame = tk.Frame(main_frame, bg='#e8e8e8', bd=2, relief='ridge')
        self.drop_frame.grid(row=2, column=0, sticky=(tk.W, tk.E), pady=(0, 20))
        self.drop_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(2, weight=1)
        
        drop_label = tk.Label(self.drop_frame, 
                             text="📁 Drag & Drop Excel file here\nor click 'Browse' button\n\nاکسل فایل را اینجا بکشید\nیا دکمه 'انتخاب' را کلیک کنید",
                             bg='#e8e8e8', font=('Arial', 12), fg='#666666',
                             justify='center')
        drop_label.grid(row=0, column=0, pady=50, padx=20)
        
        # Enable drag and drop
        self.drop_frame.drop_target_register(DND_FILES)
        self.drop_frame.dnd_bind('<<Drop>>', self.on_drop)
        
        # Browse button
        browse_btn = ttk.Button(main_frame, text="📂 Browse File / انتخاب فایل", 
                               command=self.browse_file)
        browse_btn.grid(row=3, column=0, pady=(0, 10))
        
        # File path display
        self.file_path_var = tk.StringVar()
        file_path_label = ttk.Label(main_frame, textvariable=self.file_path_var,
                                   foreground='blue', font=('Arial', 9))
        file_path_label.grid(row=4, column=0, pady=(0, 20))
        
        # Process button
        self.process_btn = ttk.Button(main_frame, text="🔄 Process & Consolidate / پردازش و تجمیع", 
                                     command=self.process_file, state='disabled')
        self.process_btn.grid(row=5, column=0, pady=(0, 10))
        
        # Progress bar
        self.progress_var = tk.StringVar(value="Ready to process...")
        progress_label = ttk.Label(main_frame, textvariable=self.progress_var)
        progress_label.grid(row=6, column=0, pady=(0, 5))
        
        self.progress_bar = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress_bar.grid(row=7, column=0, sticky=(tk.W, tk.E), pady=(0, 20))
        
        # Results area
        results_frame = ttk.LabelFrame(main_frame, text="Results / نتایج", padding="10")
        results_frame.grid(row=8, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        results_frame.columnconfigure(0, weight=1)
        
        self.results_text = tk.Text(results_frame, height=6, width=70, 
                                   font=('Consolas', 9), state='disabled')
        scrollbar = ttk.Scrollbar(results_frame, orient="vertical", 
                                 command=self.results_text.yview)
        self.results_text.configure(yscrollcommand=scrollbar.set)
        
        self.results_text.grid(row=0, column=0, sticky=(tk.W, tk.E))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        # Status
        self.status_var = tk.StringVar(value="Ready")
        status_label = ttk.Label(main_frame, textvariable=self.status_var, 
                                font=('Arial', 9), foreground='green')
        status_label.grid(row=9, column=0, pady=10)
        
        self.file_path = None
    
    def format_time_value(self, cell_value):
        """Format time values to HH:mm format"""
        if cell_value is None:
            return ""
        
        try:
            # If it's already a string
            if isinstance(cell_value, str):
                cell_value = cell_value.strip()
                if cell_value == "" or cell_value.lower() == "none":
                    return ""
                
                # Handle HH:mm:ss format - convert to HH:mm
                if ":" in cell_value:
                    parts = cell_value.split(":")
                    if len(parts) >= 2:
                        try:
                            hours = int(parts[0])
                            minutes = int(parts[1])
                            return f"{hours:02d}:{minutes:02d}"
                        except:
                            return cell_value
                return cell_value
            
            # If it's a time object
            elif isinstance(cell_value, time):
                return cell_value.strftime('%H:%M')
            
            # If it's a datetime object
            elif isinstance(cell_value, datetime):
                return cell_value.strftime('%H:%M')
            
            # If it's a number (Excel decimal time format like 0.333333 for 8:00)
            elif isinstance(cell_value, (int, float)):
                if 0 <= cell_value <= 1:  # Excel time format
                    total_seconds = cell_value * 24 * 3600
                    hours = int(total_seconds // 3600)
                    minutes = int((total_seconds % 3600) // 60)
                    return f"{hours:02d}:{minutes:02d}"
                else:
                    return str(cell_value)
            
            return str(cell_value) if cell_value else ""
            
        except Exception:
            return str(cell_value) if cell_value else ""
    
    def format_employee_id(self, cell_value):
        """Format employee ID to remove unnecessary decimal places"""
        if cell_value is None:
            return ""
        
        try:
            # If it's a float that represents a whole number, convert to int
            if isinstance(cell_value, float):
                if cell_value.is_integer():
                    return str(int(cell_value))
                else:
                    # Keep original precision if it's not a whole number
                    return str(cell_value)
            
            # If it's already an int, convert to string
            elif isinstance(cell_value, int):
                return str(cell_value)
            
            # If it's a string, return as is (but clean it)
            elif isinstance(cell_value, str):
                cleaned = cell_value.strip()
                # Try to convert to number and back to remove .0
                try:
                    if '.' in cleaned and cleaned.replace('.', '').isdigit():
                        float_val = float(cleaned)
                        if float_val.is_integer():
                            return str(int(float_val))
                    return cleaned
                except:
                    return cleaned
            
            return str(cell_value)
            
        except Exception:
            return str(cell_value) if cell_value else ""
    
    def log_message(self, message):
        """Add message to results text area"""
        self.results_text.config(state='normal')
        self.results_text.insert(tk.END, message + '\n')
        self.results_text.see(tk.END)
        self.results_text.config(state='disabled')
        self.root.update()
    
    def on_drop(self, event):
        """Handle drag and drop"""
        file_path = event.data.strip('{}')  # Remove curly braces
        if file_path.lower().endswith(('.xlsx', '.xls')):
            self.file_path = file_path
            self.file_path_var.set(f"Selected: {os.path.basename(file_path)}")
            self.process_btn.config(state='normal')
            self.status_var.set("File selected - Ready to process")
            self.log_message(f"✓ File selected: {os.path.basename(file_path)}")
        else:
            messagebox.showerror("Error", "Please select an Excel file (.xlsx or .xls)")
    
    def browse_file(self):
        """Browse for Excel file"""
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.file_path = file_path
            self.file_path_var.set(f"Selected: {os.path.basename(file_path)}")
            self.process_btn.config(state='normal')
            self.status_var.set("File selected - Ready to process")
            self.log_message(f"✓ File selected: {os.path.basename(file_path)}")
    
    def process_file_thread(self):
        """Process file in separate thread using openpyxl for raw cell access"""
        try:
            self.progress_bar.start(10)
            self.progress_var.set("Processing... Please wait...")
            self.status_var.set("Processing...")
            
            # Load workbook with openpyxl for raw cell access
            self.log_message("📖 Loading Excel file...")
            workbook = openpyxl.load_workbook(self.file_path, data_only=True)
            sheet_names = workbook.sheetnames
            
            self.log_message(f"📋 Found {len(sheet_names)} sheets: {', '.join(sheet_names)}")
            
            # Define standard headers (fixed)
            standard_headers = ['شماره پرسنلی', 'نام', 'نام خانوادگی', 'تاریخ', 'ساعت', 'روز بعد']
            self.log_message(f"📝 Using standard headers: {standard_headers}")
            
            # Collect all data
            all_data = []
            processed_sheets = 0
            
            for sheet_name in sheet_names:
                try:
                    self.log_message(f"🔄 Processing sheet: {sheet_name}")
                    worksheet = workbook[sheet_name]
                    
                    # Get max row and column
                    max_row = worksheet.max_row
                    max_col = min(worksheet.max_column, 6)  # Limit to 6 columns
                    
                    if max_row <= 1:  # Only header or empty
                        self.log_message(f"⚠️  Skipped sheet with no data: {sheet_name}")
                        continue
                    
                    # Read data starting from row 2 (skip header row)
                    sheet_data = []
                    rows_processed = 0
                    
                    for row_num in range(2, max_row + 1):  # Start from row 2
                        row_data = []
                        has_data = False
                        
                        for col_num in range(1, 7):  # Columns A to F (1-6)
                            if col_num <= max_col:
                                cell = worksheet.cell(row=row_num, column=col_num)
                                cell_value = cell.value
                                
                                # Format time for column 5 (ساعت)
                                if col_num == 5:  # Time column
                                    formatted_value = self.format_time_value(cell_value)
                                    row_data.append(formatted_value)
                                    if formatted_value:
                                        has_data = True
                                # Format employee ID for column 1 (شماره پرسنلی)
                                elif col_num == 1:  # Employee ID column
                                    formatted_value = self.format_employee_id(cell_value)
                                    row_data.append(formatted_value)
                                    if formatted_value:
                                        has_data = True
                                else:
                                    # Convert None to empty string, preserve other formats
                                    if cell_value is None:
                                        formatted_value = ""
                                    elif isinstance(cell_value, float) and cell_value.is_integer():
                                        # Convert float like 403057.0 to integer string 403057
                                        formatted_value = str(int(cell_value))
                                    else:
                                        formatted_value = str(cell_value)
                                    
                                    row_data.append(formatted_value)
                                    if formatted_value and formatted_value != "None":
                                        has_data = True
                            else:
                                row_data.append("")  # Add empty string for missing columns
                        
                        # Only add row if it has some data in the first 4 columns (important columns)
                        if has_data and any(str(row_data[i]).strip() for i in range(4) if row_data[i]):
                            sheet_data.append(row_data)
                            rows_processed += 1
                    
                    if sheet_data:
                        all_data.extend(sheet_data)
                        processed_sheets += 1
                        self.log_message(f"✓ Processed {rows_processed} data rows from {sheet_name}")
                    else:
                        self.log_message(f"⚠️  No valid data rows found in {sheet_name}")
                        
                except Exception as e:
                    self.log_message(f"❌ Error processing sheet {sheet_name}: {str(e)}")
                    continue
            
            workbook.close()
            
            if not all_data:
                raise Exception("No valid data found in any sheets")
            
            self.log_message("🔗 Creating consolidated dataframe...")
            
            # Create DataFrame with our collected data
            consolidated_df = pd.DataFrame(all_data, columns=standard_headers)
            
            # Final cleanup - remove rows where first 3 columns are all empty
            consolidated_df = consolidated_df[
                (consolidated_df.iloc[:, 0].astype(str).str.strip() != "") |
                (consolidated_df.iloc[:, 1].astype(str).str.strip() != "") |
                (consolidated_df.iloc[:, 2].astype(str).str.strip() != "")
            ]
            
            # Create output filename with timestamp
            input_dir = os.path.dirname(self.file_path)
            input_name = os.path.splitext(os.path.basename(self.file_path))[0]
            
            # Create timestamp string (YYYY-MM-DD_HH-MM-SS format)
            timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            output_path = os.path.join(input_dir, f"{input_name}_consolidated_{timestamp}.xlsx")
            
            # Save consolidated file with RTL formatting
            self.log_message(f"💾 Saving to: {os.path.basename(output_path)}")
            
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                consolidated_df.to_excel(writer, sheet_name='Consolidated_Data', index=False)
                
                # Get the worksheet for formatting
                worksheet = writer.sheets['Consolidated_Data']
                
                # Set worksheet to Right-to-Left (RTL)
                worksheet.sheet_view.rightToLeft = True
                
                # Auto-adjust column widths
                for column in worksheet.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 50)  # Max width of 50
                    worksheet.column_dimensions[column_letter].width = adjusted_width
                
                # Optional: Set text alignment for better RTL appearance
                from openpyxl.styles import Alignment
                rtl_alignment = Alignment(horizontal='right', vertical='center')
                
                # Apply RTL alignment to all cells
                for row in worksheet.iter_rows():
                    for cell in row:
                        cell.alignment = rtl_alignment
            
            self.progress_bar.stop()
            self.progress_var.set("Completed successfully!")
            self.status_var.set("✓ Success!")
            
            self.log_message("=" * 50)
            self.log_message("🎉 CONSOLIDATION COMPLETED!")
            self.log_message(f"📊 Total sheets processed: {processed_sheets}")
            self.log_message(f"📈 Total rows: {len(consolidated_df)}")
            self.log_message(f"📁 Output file: {os.path.basename(output_path)}")
            self.log_message(f"📍 Location: {input_dir}")
            self.log_message("=" * 50)
            
            # Show success message
            messagebox.showinfo("Success! / موفقیت!", 
                              f"File consolidated successfully!\n"
                              f"Output: {os.path.basename(output_path)}\n"
                              f"Total rows: {len(consolidated_df)}\n"
                              f"Sheets processed: {processed_sheets}")
            
        except Exception as e:
            self.progress_bar.stop()
            self.progress_var.set("Error occurred")
            self.status_var.set("❌ Error")
            error_msg = f"❌ Error: {str(e)}"
            self.log_message(error_msg)
            messagebox.showerror("Error", f"An error occurred:\n{str(e)}")
        finally:
            self.process_btn.config(state='normal')
    
    def process_file(self):
        """Start processing in separate thread"""
        if not self.file_path:
            messagebox.showerror("Error", "Please select a file first")
            return
        
        self.process_btn.config(state='disabled')
        self.results_text.config(state='normal')
        self.results_text.delete(1.0, tk.END)
        self.results_text.config(state='disabled')
        
        # Start processing in separate thread
        thread = threading.Thread(target=self.process_file_thread)
        thread.daemon = True
        thread.start()

def main():
    # Create the main window with drag and drop support
    root = TkinterDnD.Tk()
    
    # Set window icon (optional)
    try:
        root.iconbitmap('icon.ico')  # Add an icon file if you have one
    except:
        pass
    
    app = ExcelConsolidatorApp(root)
    
    # Center window on screen
    root.update_idletasks()
    width = root.winfo_width()
    height = root.winfo_height()
    x = (root.winfo_screenwidth() // 2) - (width // 2)
    y = (root.winfo_screenheight() // 2) - (height // 2)
    root.geometry(f"{width}x{height}+{x}+{y}")
    
    root.mainloop()

if __name__ == "__main__":
    main()