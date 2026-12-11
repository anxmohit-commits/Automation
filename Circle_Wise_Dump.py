    import pandas as pd
    import os
    import threading
    from tkinter import Tk, filedialog, messagebox, scrolledtext, ttk
    from tkinter import Frame, Label, Button, StringVar
    import tkinter.font as tkFont

    class SDAProcessorGUI:
        def __init__(self, root):
            self.root = root
            self.root.title("Site Data Automation (SDA) - Excel to CSV Converter")
            self.root.geometry("950x750")
            self.root.configure(bg='#2c3e50')
            
            self.folder_path = StringVar(value="")
            self.output_folder = StringVar(value="")
            self.date_input = StringVar(value="")
            self.is_processing = False
            
            self.setup_gui()
        
        def setup_gui(self):
            # Header
            header = Frame(self.root, bg='#34495e', height=60)
            header.pack(fill='x', padx=0, pady=0)
            
            title_font = tkFont.Font(family="Arial", size=16, weight="bold")
            title = Label(header, text="📊 SDA - Excel to CSV Converter", 
                        font=title_font, bg='#34495e', fg='#ecf0f1')
            title.pack(pady=15)
            
            # === INPUT SECTION ===
            input_frame = Frame(self.root, bg='white', relief='groove', bd=2)
            input_frame.pack(padx=15, pady=10, fill='x')
            
            Label(input_frame, text="INPUT SETTINGS", font=("Arial", 11, "bold"), 
                bg='white', fg='#2c3e50').pack(anchor='w', padx=10, pady=8)
            
            # Source Folder
            Label(input_frame, text="Source Excel Folder:", bg='white', font=("Arial", 10)).pack(anchor='w', padx=20, pady=3)
            folder_frame = Frame(input_frame, bg='white')
            folder_frame.pack(fill='x', padx=20, pady=5)
            
            Label(folder_frame,text=self.folder_path, bg='#ecf0f1', fg='#2c3e50', 
                font=("Arial", 9), wraplength=650).pack(side='left', fill='x', expand=True, padx=5)
            Button(folder_frame, text="Browse", command=self.select_input_folder, 
                bg='#3498db', fg='white', padx=15, pady=5).pack(side='right', padx=5)
            
            # Output Folder
            Label(input_frame, text="Output CSV Folder:", bg='white', font=("Arial", 10)).pack(anchor='w', padx=20, pady=3)
            output_frame = Frame(input_frame, bg='white')
            output_frame.pack(fill='x', padx=20, pady=5)
            
            Label(output_frame, text=self.output_folder, bg='#ecf0f1', fg='#2c3e50', 
                font=("Arial", 9), wraplength=650).pack(side='left', fill='x', expand=True, padx=5)
            Button(output_frame, text="Browse", command=self.select_output_folder, 
                bg='#3498db', fg='white', padx=15, pady=5).pack(side='right', padx=5)
            
            # Date Input
            Label(input_frame, text="Date to Add (DD-MMM-YYYY):", bg='white', font=("Arial", 10)).pack(anchor='w', padx=20, pady=3)
            date_frame = Frame(input_frame, bg='white')
            date_frame.pack(fill='x', padx=20, pady=5)
            
            ttk.Entry(date_frame, textvariable=self.date_input, width=30, font=("Arial", 10)).pack(side='left', padx=5)
            
            # === LOG SECTION ===
            log_frame = Frame(self.root, bg='white', relief='groove', bd=2)
            log_frame.pack(padx=15, pady=10, fill='both', expand=True)
            
            Label(log_frame, text="PROCESSING LOG", font=("Arial", 11, "bold"), 
                bg='white', fg='#2c3e50').pack(anchor='w', padx=10, pady=8)
            
            self.log_area = scrolledtext.ScrolledText(log_frame, height=14, width=110, 
                                                    bg='#1e1e1e', fg='#00ff00', 
                                                    font=("Courier New", 9))
            self.log_area.pack(padx=10, pady=5, fill='both', expand=True)
            
            # Progress Bar
            self.progress = ttk.Progressbar(log_frame, mode='indeterminate')
            self.progress.pack(padx=10, pady=5, fill='x')
            
            # Status
            self.status_label = Label(log_frame, text="Ready", bg='white', fg='#27ae60', font=("Arial", 10, "bold"))
            self.status_label.pack(anchor='w', padx=10, pady=5)
            
            # === BUTTONS ===
            button_frame = Frame(self.root, bg='#2c3e50')
            button_frame.pack(padx=15, pady=10, fill='x')
            
            Button(button_frame, text="▶ START CONVERSION", command=self.start_processing, 
                bg='#27ae60', fg='white', font=("Arial", 11, "bold"), padx=20, pady=8).pack(side='left', padx=5)
            
            Button(button_frame, text="CLEAR LOG", command=self.clear_log, 
                bg='#f39c12', fg='white', padx=15, pady=8).pack(side='left', padx=5)
            
            Button(button_frame, text="EXIT", command=self.root.quit, 
                bg='#e74c3c', fg='white', padx=15, pady=8).pack(side='right', padx=5)
        
        def log(self, message):
            self.log_area.insert('end', message + '\n')
            self.log_area.see('end')
            self.root.update()
        
        def clear_log(self):
            self.log_area.delete('1.0', 'end')
        
        def select_input_folder(self):
            path = filedialog.askdirectory(title="Select Source Excel Folder")
            if path:
                self.folder_path.set(path)
                self.log(f"Input: {path}")
        
        def select_output_folder(self):
            path = filedialog.askdirectory(title="Select Output CSV Folder")
            if path:
                self.output_folder.set(path)
                self.log(f"Output: {path}")
        
        def start_processing(self):
            if not self.folder_path.get():
                messagebox.showerror("Error", "Source folder select!")
                return
            
            if not self.output_folder.get():
                messagebox.showerror("Error", "Output folder select!")
                return
            
            thread = threading.Thread(target=self.process_files)
            thread.start()
        
        def process_files(self):
            self.is_processing = True
            self.progress.start()
            self.status_label.config(text="Processing...", fg='#f39c12')
            
            folder_path = self.folder_path.get()
            output_folder = self.output_folder.get()
            today_date = self.date_input.get()
            
            try:
                self.log("=" * 70)
                self.log("START CONVERSION")
                self.log("=" * 70)
                
                files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx')]
                self.log(f"Found {len(files)} Excel files\n")
                
                success_count = 0
                
                for i, filename in enumerate(files):
                    try:
                        file_path = os.path.join(folder_path, filename)
                        csv_filename = filename.replace('.xlsx', '.csv')
                        csv_file_path = os.path.join(output_folder, csv_filename)
                        
                        self.log(f"[{i+1}/{len(files)}] Processing: {filename}")
                        
                        # Read Excel with openpyxl
                        df = pd.read_excel(file_path, skiprows=1)
                        
                        # Remove last row
                        if not df.empty:
                            df = df.iloc[:-1]
                        
                        # Add Date column - CONDITIONAL based on SR_No
                        if 'SR_No' in df.columns:
                            # Date sirf un rows mein jaha SR_No hai
                            df.insert(0, 'Date', '')
                            df.loc[df['SR_No'].notna() & (df['SR_No'].astype(str).str.strip() != ''), 'Date'] = today_date
                        else:
                            # Agar SR_No column nahi hai toh sab rows mein date daal do
                            df.insert(0, 'Date', today_date)
                        
                        if 'SR_No' in df.columns:
                        df = df.drop(columns=['SR_No'])
                            
                    
                        # Save as CSV
                        df.to_csv(csv_file_path, index=False, encoding='utf-8-sig')
                        
                        self.log(f"         -> {csv_filename} [{len(df)} rows]")
                        success_count += 1
                        
                    except Exception as e:
                        self.log(f"         ERROR: {str(e)[:60]}")
                
                self.log("\n" + "=" * 70)
                self.log(f"COMPLETED: {success_count}/{len(files)} files converted")
                self.log("=" * 70)
                self.status_label.config(text=f"Complete! {success_count} files converted", fg='#27ae60')
                messagebox.showinfo("Success", f"Done!\n\n{success_count} Excel files converted to CSV\n\nLocation: {output_folder}")
            
            except Exception as e:
                self.log(f"\nERROR: {str(e)}")
                self.status_label.config(text=f"Error: {str(e)[:50]}", fg='#e74c3c')
                messagebox.showerror("Error", f"Error: {e}")
            
            finally:
                self.progress.stop()
                self.is_processing = False

    if __name__ == "__main__":
        root = Tk()
        app = SDAProcessorGUI(root)
        root.mainloop()
