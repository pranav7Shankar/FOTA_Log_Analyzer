import os
import re
import smtplib
import sys
import time
import shutil
import logging
import random
import threading
import subprocess
from tkinter import simpledialog
import pandas as pd
import openpyxl
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from xml.etree import ElementTree as ET
from PIL import Image, ImageTk
from ttkthemes import ThemedTk
import tkinter as tk
from tkinter import (
    Toplevel, StringVar, messagebox, filedialog, OptionMenu, ttk, Menu
)
import win32com.client as win32
import subprocess
from tkinter import simpledialog, messagebox
import tkinter as tk
from tkinter import Toplevel, Text, Label, Button
import tkinter.scrolledtext as scrolledtext


class BaseToolInterface:
    def add_logo_copyright(self, parent_frame):
        """Add logo and copyright to bottom of the interface"""
        # Create a container frame for bottom area
        bottom_container = ttk.Frame(parent_frame)
        bottom_container.pack(side='bottom', fill='x', pady=(5, 0))
        
        # Add console above the logo
        self.status_terminal = scrolledtext.ScrolledText(
            bottom_container,
            height=15,  # Increased console size
            wrap=tk.WORD,
            state='disabled',
            bg='#1e1e1e',
            fg='#ffffff',
            font=('Consolas', 8)
        )
        self.status_terminal.pack(fill='x', pady=(0, 4))
        
        # Logo and copyright frame
        logo_frame = ttk.Frame(bottom_container)
        logo_frame.pack(fill='x', pady=(0, 5))
        
        try:
            self.logo_img = ImageTk.PhotoImage(Image.open('logo.png').resize((100, 75)))
            ttk.Label(logo_frame, image=self.logo_img).pack(side='left', padx=10)
        except Exception as e:
            ttk.Label(logo_frame, text="[LOGO]", font=('Arial', 10)).pack(side='left', padx=5)
        
        ttk.Label(
            logo_frame,
            text="© 2025 MS/EVC-CE3-XC v1.0",
            font=('Arial', 8, 'italic'),
            foreground='#666666'
        ).pack(side='right',padx=15)

    def log_status(self, message):
        """Update status terminal"""
        self.status_terminal.config(state='normal')
        self.status_terminal.insert('end', f"> {message}\n")
        self.status_terminal.config(state='disabled')
        self.status_terminal.see('end')

class Tool1Interface(ttk.Frame, BaseToolInterface):
    def __init__(self, parent):
        super().__init__(parent)
        self.current_option = None
        self.selected_files = []
        
        # Configure layout
        self.left_panel = ttk.Frame(self, width=150, style='LeftPanel.TFrame')
        self.left_panel.pack(side='left', fill='y')
        self.left_panel.pack_propagate(False)
        
        main_content = ttk.Frame(self)
        main_content.pack(side='right', expand=True, fill='both')
        
        self.add_logo_copyright(main_content)
        self.create_options()
        self.create_file_interface(main_content)
        self.configure_styles()
        self.show_content('A')

        # Add a progress bar and status label
        self.progress_bar = ttk.Progressbar(main_content, orient="horizontal", length=400, mode="determinate")
        self.progress_bar.pack(pady=10, fill='x')

        self.status_label = ttk.Label(main_content, text="Status: Ready", style='Status.TLabel')
        self.status_label.pack(pady=5, fill='x')

    def configure_styles(self):
        style = ttk.Style()
        style.configure('LeftPanel.TFrame', background='#f0f0f0')
        style.configure('Option.TButton', width=15, font=('Arial', 10), padding=5)
        style.configure('Active.TButton', background='#d1e7ff')
        style.configure('Heading.TLabel', font=('Arial', 10, 'bold'), padding=(0, 5, 0, 2))
        style.configure('Status.TLabel', font=('Arial', 10), foreground='blue')

        # Configure progress bar colors
        style.configure('Red.Horizontal.TProgressbar', background='red')
        style.configure('Orange.Horizontal.TProgressbar', background='orange')
        style.configure('Green.Horizontal.TProgressbar', background='green')

        # Configure Process button colors
  
        style.configure('ProcessButton.Default.TButton', background='#ADD8E6', foreground='black', font=('Arial', 10), padding=5)  # Light blue
        style.configure('ProcessButton.Processing.TButton', background='light green', font=('Arial', 10), padding=5)

    def update_status(self, message):
        """Update the status label with a new message."""
        self.status_label.config(text=f"Status: {message}")
        self.update_idletasks()  # Force update the GUI
    
    def update_progress(self, value):
        """Update the progress bar with a new value."""
        self.progress_bar['value'] = value
        self.update_idletasks()  # Force update the GUI

        # Change progress bar color based on value
        if value < 33:
            self.progress_bar.configure(style='Red.Horizontal.TProgressbar')
        elif value < 99:
            self.progress_bar.configure(style='Orange.Horizontal.TProgressbar')
        else:
            self.progress_bar.configure(style='Green.Horizontal.TProgressbar')

    def create_options(self):
        options_frame = ttk.Frame(self.left_panel)
        options_frame.pack(pady=10, fill='x')
        
        options = [("Master Logs", 'A')]
        self.buttons = {}
        
        for text, key in options:
            btn = ttk.Button(
                options_frame,
                text=text,
                command=lambda k=key: self.show_content(k),
                style='Option.TButton'
            )
            btn.pack(pady=3, fill='x')
            self.buttons[key] = btn

    def create_file_interface(self, parent):
        # Main content area
        content_frame = ttk.Frame(parent)
        content_frame.pack(fill='both', expand=True, padx=5, pady=5)

        # Add heading for file selection
        ttk.Label(content_frame, text="Select Log Files", style='Heading.TLabel')\
            .pack(fill='x', pady=(0, 5))

        # Browse button and file list
        browse_frame = ttk.Frame(content_frame)
        browse_frame.pack(fill='x', pady=(0, 10))
        
        ttk.Button(browse_frame, text="Browse", command=self.browse_log_files, width=15)\
            .pack(side='left', padx=2)
        

        # File list with scrollbars
        list_frame = ttk.Frame(content_frame)
        list_frame.pack(fill='both', expand=True)
        
        self.file_list = tk.Listbox(
            list_frame,
            height=6,
            selectmode=tk.EXTENDED,
            font=('Arial', 9)
        )
        scroll_y = ttk.Scrollbar(list_frame, orient='vertical', command=self.file_list.yview)
        scroll_x = ttk.Scrollbar(list_frame, orient='horizontal', command=self.file_list.xview)
        
        self.file_list.config(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        
        self.file_list.grid(row=0, column=0, sticky='nsew')
        scroll_y.grid(row=0, column=1, sticky='ns')
        scroll_x.grid(row=1, column=0, sticky='ew')
        
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)

        # Process and Clear buttons
        button_frame = ttk.Frame(content_frame)
        button_frame.pack(fill='x', pady=10)
        
        # Center the process button
        button_frame.columnconfigure(0, weight=1)
        button_frame.columnconfigure(1, weight=0)
        button_frame.columnconfigure(2, weight=1)
        
        self.process_button = ttk.Button(
        button_frame,
        text="Process",
        command=self.process_logs,
        style='ProcessButton.Default.TButton',  # Initial style
        width=15
    )
        self.process_button.grid(row=0, column=1, padx=5)
        ttk.Button(button_frame, text="Clear Files", command=self.clear_files, width=15)\
            .grid(row=0, column=2, padx=5, sticky='e')

    def show_content(self, option):
        if self.current_option:
            self.buttons[self.current_option].configure(style='Option.TButton')
        self.buttons[option].configure(style='Active.TButton')
        self.current_option = option
        # self.clear_files()
        # Find the corresponding string based on the selected code (e.g., 'A')
        options = [("Master Logs", 'A')]
        log_name = next(log for log, code in options if code == option)
        self.log_status(f"Switched to {log_name} Analysis")
        # self.log_status(f"Switched to Option {option}")

    def browse_log_files(self):
        self.reset_progress()  # Reset progress bar and status label
        files = filedialog.askopenfilenames(title="Select Files", filetypes=[("Log files", "*.log")])
        if files:
            self.selected_files = list(files)
            self.file_list.delete(0, tk.END)
            for file in self.selected_files:
                self.file_list.insert(tk.END, os.path.basename(file))
            self.log_status(f"Selected {len(self.selected_files)} files")
        else:
            self.log_status("No files selected")

    def reset_progress(self):
        """Reset the progress bar and status label to initial state."""
        self.progress_bar['value'] = 0
        self.progress_bar.configure(style='Red.Horizontal.TProgressbar')  # Reset to initial color
        self.status_label.config(text="Status: Ready")
        self.update_idletasks()  # Force update the GUI


    def process_logs(self):
        if not self.selected_files:
            self.log_status("Error: No files selected!")
            self.master.focus_force()  # Set focus to the root window
            messagebox.showerror("Error", "Please select files first", parent=self)
            self.master.focus_force()  # Set focus to the root window
            return
        # Set processing flag
        self.processing = True
        # Change button text and style to indicate processing
        self.process_button.configure(text="Processing")
        self.update_idletasks()  # Force update the GUI
        self.log_status("Processing FM Logs")

        # Run processing in a separate thread
        threading.Thread(target=self._process_files_thread).start()

        # Check if the Excel file exists in the same directory as the script
        excel_file_path = self.find_excel_file()
        if not excel_file_path:
            self.log_status("Error: Excel file not found in the script directory!")
            messagebox.showerror("Error", "Excel file not found in the script directory", parent=self)
            self.reset_process_button()  # Reset button if Excel file is not found
            return

        total_files = len(self.selected_files)
        success_count = 0
        failure_count = 0

        # Initialize progress bar
        self.progress_bar['maximum'] = total_files * 100
        self.progress_bar['value'] = 0

        for index, log_file in enumerate(self.selected_files):
            self.update_status(f"Processing {index + 1}/{total_files} files: {os.path.basename(log_file)}")
            try:
                # Process the log file with the Excel file
                state_mapping = get_state_mapping(excel_file_path, "DST",self)
                fota_stage_mapping = get_fota_stage_mapping(excel_file_path, "FOTA_Stage",self)
                rtc_mapping = get_rtc_mapping(excel_file_path, "RTC",self)
                oca_state_mapping, oca_error_code_mapping = get_oca_state_and_error_mapping(excel_file_path, "OCA",self)
                fota_last_error_mapping = get_fota_last_error_mapping(excel_file_path, "FotaLastError",self)
                vrs_mapping = get_VRS_error_mapping(excel_file_path, "VRS",self)
                vum_state_mapping = get_vum_state_mapping(excel_file_path, "VUM",self)
                fpp_state_mapping = get_fpp_state_mapping(excel_file_path, "FPP",self)
                ia_state_mapping = get_ia_state_mapping(excel_file_path, "IA",self)
                fui_eth_state_mapping = get_fui_eth_state_mapping(excel_file_path, "FUIETH",self)
                fui_dual_state_mapping = get_dual_eth_state_mapping(excel_file_path, "FUI_DUAL",self)
                

                process_log_file(
                    log_file, excel_file_path, state_mapping, fota_stage_mapping, rtc_mapping,
                    oca_state_mapping, oca_error_code_mapping, fota_last_error_mapping, vrs_mapping,
                    vum_state_mapping, fpp_state_mapping, ia_state_mapping, fui_eth_state_mapping,
                    fui_dual_state_mapping, self
                )
                success_count += 1
                self.log_status(f"Successfully processed {os.path.basename(log_file)}")
            except Exception as e:
                failure_count += 1
                self.log_status(f"Error processing {os.path.basename(log_file)}: {str(e)}")

            # Update progress bar
            self.update_progress((index + 1) * 100)

        # Final status update
        if success_count == total_files:
            self.update_status("All files processed successfully.")
            self.log_status("All files processed successfully.")
        else:
            self.update_status(f"Processed {success_count} out of {total_files} files.")
            self.log_status(f"Processed {success_count} out of {total_files} files.")
        
        # Reset the process button to its initial state
        self.reset_process_button()

    def reset_process_button(self):
        """Reset the process button to its initial state."""
        self.process_button.configure(text="Process", style='ProcessButton.Default.TButton')
        self.update_idletasks()  # Force update the GUI
        self.master.focus_force()  # Set focus to the root window

    def _process_files_thread(self):
    # Processing logic here...
        time.sleep(2)  # Simulate processing delay

    # Reset button in the main thread
        self.after(0, self.reset_process_button)

        
    
    def find_excel_file(self):
    # Define the path to the input directory
        input_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "input")
    
        # Check if the input directory exists
        if not os.path.exists(input_dir):
            self.log_status(f"Error: Input directory not found at {input_dir}")
            return None
    
        # Look for the Excel file in the input directory
        for file in os.listdir(input_dir):
            if file.endswith("FcA_FOTA_State.xlsx"):
                return os.path.join(input_dir, file)
    
        # If the Excel file is not found, log an error and return None
        self.log_status(f"Error: Excel file not found in {input_dir}")
        return None

    def clear_files(self):
        """Clear selected files, reset the interface, and clear terminal output."""
        # Clear selected files
        self.selected_files = None  # Clear the selected file
        self.file_list.delete(0, tk.END)  # Clear the file list widget

        # Clear terminal output
        if hasattr(self, 'status_terminal'):  # Check if status_terminal widget exists
            self.status_terminal.config(state='normal')  # Enable editing
            self.status_terminal.delete(1.0, tk.END)  # Clear ALL text in the terminal output
            self.status_terminal.insert(1.0, "Terminal output cleared.\n")  # Add a message at the beginning
            self.status_terminal.config(state='disabled')  # Disable editing
            self.status_terminal.see(1.0)  # Scroll to the beginning
        else:
            print("status_terminal widget not found!")  # Debugging message

        # Update status and log
        self.log_status("Cleared all selected files and terminal output.")

        # Remove focus highlight from the "Process" button
        self.master.focus_force()  # Set focus to the root window

        # Reset progress bar and status label
        self.reset_progress()

    def reset_progress(self):
        """Reset the progress bar and status label to initial state."""
        self.progress_bar['value'] = 0
        self.progress_bar.configure(style='Red.Horizontal.TProgressbar')  # Reset to initial color
        self.status_label.config(text="Status: Ready")
        self.update_idletasks()  # Force update the GUI

def get_state_mapping(excel_file, sheet_name,self):
    try:
        workbook = openpyxl.load_workbook(excel_file)
    except FileNotFoundError:
        # #print(f"Error: Excel file not found at {excel_file}")
        self.log_status(f"Error: Excel file not found at {excel_file}")
        return {}

    if sheet_name not in workbook.sheetnames:
        # #print(f"Error: Sheet '{sheet_name}' not found in Excel file")
        self.log_status(f"Error: Sheet '{sheet_name}' not found in Excel file")
        return {}

    sheet = workbook[sheet_name]
    state_mapping = {}

    for row in range(2, 76):
        dec_value_cell = sheet.cell(row=row, column=2).value
        state_string_cell = sheet.cell(row=row, column=1).value

        if dec_value_cell is not None and state_string_cell is not None:
            if isinstance(dec_value_cell, (int, float)):
                cleaned_state_string = re.sub(r'\s*///<.*', '', state_string_cell.strip())
                state_mapping[int(dec_value_cell)] = cleaned_state_string
            else:
                # print(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")
                self.log_status(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")

    return state_mapping

def get_fpp_state_mapping(excel_file, sheet_name,self):
    try:
        workbook = openpyxl.load_workbook(excel_file)
    except FileNotFoundError:
        #print(f"Error: Excel file not found at {excel_file}")
        self.log_status(f"Error: Excel file not found at {excel_file}")
        return {}

    if sheet_name not in workbook.sheetnames:
        #print(f"Error: Sheet '{sheet_name}' not found in Excel file")
        self.log_status(f"Error: Sheet '{sheet_name}' not found in Excel file")
        return {}

    sheet = workbook[sheet_name]
    state_mapping = {}

    for row in range (1, 14):
        dec_value_cell = sheet.cell(row=row, column=2).value
        state_string_cell = sheet.cell(row=row, column=1).value

        if dec_value_cell is not None and state_string_cell is not None:
            if isinstance(dec_value_cell, (int, float)):
                cleaned_state_string = re.sub(r'\s*///<.*', '', state_string_cell.strip())
                state_mapping[int(dec_value_cell)] = cleaned_state_string
            else:
                # print(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")
                self.log_status(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")

    return state_mapping

def get_ia_state_mapping(excel_file, sheet_name,self):
    try:
        workbook = openpyxl.load_workbook(excel_file)
    except FileNotFoundError:
        #print(f"Error: Excel file not found at {excel_file}")
        self.log_status(f"Error: Excel file not found at {excel_file}")
        return {}

    if sheet_name not in workbook.sheetnames:
        #print(f"Error: Sheet '{sheet_name}' not found in Excel file")
        self.log_status(f"Error: Sheet '{sheet_name}' not found in Excel file")
        return {}

    sheet = workbook[sheet_name]
    state_mapping = {}

    for row in range(2, 48):
        dec_value_cell = sheet.cell(row=row, column=2).value
        state_string_cell = sheet.cell(row=row, column=1).value

        if dec_value_cell is not None and state_string_cell is not None:
            if isinstance(dec_value_cell, (int, float)):
                cleaned_state_string = re.sub(r'\s*///<.*', '', state_string_cell.strip())
                state_mapping[int(dec_value_cell)] = cleaned_state_string
            else:
                # print(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")
                self.log_status(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")

    return state_mapping

def get_fui_eth_state_mapping(excel_file, sheet_name,self):
    try:
        workbook = openpyxl.load_workbook(excel_file)
    except FileNotFoundError:
        #print(f"Error: Excel file not found at {excel_file}")
        self.log_status(f"Error: Excel file not found at {excel_file}")
        return {}

    if sheet_name not in workbook.sheetnames:
        #print(f"Error: Sheet '{sheet_name}' not found in Excel file")
        self.log_status(f"Error: Sheet '{sheet_name}' not found in Excel file")
        return {}

    sheet = workbook[sheet_name]
    state_mapping = {}

    for row in range(2, 42):
        dec_value_cell = sheet.cell(row=row, column=2).value
        state_string_cell = sheet.cell(row=row, column=1).value

        if dec_value_cell is not None and state_string_cell is not None:
            if isinstance(dec_value_cell, (int, float)):
                cleaned_state_string = re.sub(r'\s*///<.*', '', state_string_cell.strip())
                state_mapping[int(dec_value_cell)] = cleaned_state_string
            else:
                # print(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")
                self.log_status(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")

    return state_mapping

def get_dual_eth_state_mapping(excel_file, sheet_name,self):
    try:
        workbook = openpyxl.load_workbook(excel_file)
    except FileNotFoundError:
        #print(f"Error: Excel file not found at {excel_file}")
        self.log_status(f"Error: Excel file not found at {excel_file}")
        return {}

    if sheet_name not in workbook.sheetnames:
        #print(f"Error: Sheet '{sheet_name}' not found in Excel file")
        self.log_status(f"Error: Sheet '{sheet_name}' not found in Excel file")
        return {}

    sheet = workbook[sheet_name]
    state_mapping = {}

    for row in range(3, 46):
        dec_value_cell = sheet.cell(row=row, column=3).value
        state_string_cell = sheet.cell(row=row, column=2).value

        if dec_value_cell is not None and state_string_cell is not None:
            if isinstance(dec_value_cell, (int, float)):
                cleaned_state_string = re.sub(r'\s*///<.*', '', state_string_cell.strip())
                state_mapping[int(dec_value_cell)] = cleaned_state_string
            else:
                # print(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")
                self.log_status(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")

    return state_mapping


def clean_error_string(error_string,self):
    # Match the pattern and keep only the part before the first comma
    cleaned_string = re.sub(r'(= [^,]*),.*', r'\1', error_string)

    # Remove trailing whitespace and any trailing commas
    cleaned_string = cleaned_string.rstrip(',').rstrip()

    # Keep only printable characters
    cleaned_string = ''.join(char for char in cleaned_string if char.isprintable())

    return cleaned_string

def process_log_file(log_file_path, excel_file_path, state_mapping, fota_stage_mapping, rtc_mapping,
                      oca_state_mapping, oca_error_code_mapping, fota_last_error_mapping, vrs_mapping,
                      vum_state_mapping, fpp_state_mapping, ia_state_mapping, fui_eth_state_mapping, fui_dual_state_mapping,self):
    try:
        workbook = openpyxl.load_workbook(excel_file_path)
        sheet = workbook['DST']
        output_file_name = os.path.splitext(os.path.basename(log_file_path))[0] + '_Log_String_Converted_Data.log'
        output_file_path = os.path.join(os.path.dirname(log_file_path), output_file_name)

        with open(output_file_path, 'w') as modified_log_file:
            with open(log_file_path, 'r') as log_file:
                for line in log_file:
                    updated_line = line.strip()
                    changes_made = False

                    if 'DST:' in updated_line:
                        match = re.search(r'State=0x([0-9A-Fa-f]+)', updated_line)
                        if match:
                            hex_value = match.group(1)
                            state_decimal = int(hex_value, 16)
                            if state_decimal in state_mapping:
                                state_description = state_mapping[state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f'State=0x{hex_value}',
                                    f'State=0x{hex_value} ({state_description})'
                                )
                                changes_made = True

                        changing_state_match = re.search(r'Changing state to 0x([0-9A-Fa-f]+)', updated_line)
                        if changing_state_match:
                            changing_hex_value = changing_state_match.group(1)
                            changing_state_decimal = int(changing_hex_value, 16)
                            if changing_state_decimal in state_mapping:
                                changing_state_description = state_mapping[changing_state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f'Changing state to 0x{changing_hex_value}',
                                    f'Changing state to 0x{changing_hex_value} ({changing_state_description})'
                                )
                                changes_made = True

                        # Process ErrCode matches in the line
                        error_code_matches = re.findall(r'ErrCode=0x([0-9A-Fa-f]+)', updated_line)

                        if error_code_matches:
                            for error_hex_value in error_code_matches:
                                try:
                                    # Convert hexadecimal to decimal
                                    error_decimal = int(error_hex_value, 16)

                                    # Search for matching Dec value in the Excel sheet
                                    error_found_in_excel = False
                                    for row in sheet.iter_rows(min_row=77, values_only=True):  # Start from row 77
                                        dec_value = row[1]  # Assuming Dec is in the second column
                                        error_string = row[0]  # Assuming Errors is in the first column

                                        if dec_value == error_decimal:
                                            # Clean the error string before appending
                                            clean_error = clean_error_string(error_string,self)
                                            # Match found, replace the ErrCode part in the log line
                                            updated_line = updated_line.replace(f"ErrCode=0x{error_hex_value}",
                                                                                f"ErrCode=0x{error_hex_value} ({clean_error})")
                                            error_found_in_excel = True
                                            changes_made = True
                                            break

                                except ValueError:
                                    print(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")
                                    self.log_status(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")

                    if 'FotaStage' in updated_line:
                        from_value = extract_hex_value(updated_line, 'From')
                        to_value = extract_hex_value(updated_line, 'To')
                        if from_value is not None and to_value is not None:
                            from_stage_str = f'From=0x{from_value:X}'
                            to_stage_str = f'To=0x{to_value:X}'

                            if from_value in fota_stage_mapping:
                                from_stage_str += f' ({fota_stage_mapping[from_value]})'

                            if to_value in fota_stage_mapping:
                                to_stage_str += f' ({fota_stage_mapping[to_value]})'

                            updated_line = updated_line.replace(f'From=0x{from_value:X}', from_stage_str)
                            updated_line = updated_line.replace(f'To=0x{to_value:X}', to_stage_str)

                    if 'FotaLastError' in updated_line:
                        match_from = re.search(r'FotaLastError:From=0x([0-9A-Fa-f]+)', updated_line)
                        match_to = re.search(r'To=0x([0-9A-Fa-f]+)', updated_line)

                        if match_from and match_to:
                            from_hex_value = match_from.group(1)
                            to_hex_value = match_to.group(1)

                            # Convert hex to decimal
                            from_decimal = int(from_hex_value, 16)
                            to_decimal = int(to_hex_value, 16)

                            # Lookup the decimal in the Excel mapping
                            from_string_value = fota_last_error_mapping.get(from_decimal, 'Unknown')
                            to_string_value = fota_last_error_mapping.get(to_decimal, 'Unknown')

                            # Replace in the log line and clean data
                            updated_line = updated_line.replace(
                                f'From=0x{from_hex_value}',
                                f'From=0x{from_hex_value} ({from_string_value})'
                            )

                            updated_line = updated_line.replace(
                                f'To=0x{to_hex_value}',
                                f'To=0x{to_hex_value} ({to_string_value})'
                            )

                    if 'OCA' in updated_line:
                        match = re.search(r'State=0x([0-9A-Fa-f]+)', updated_line)
                        if match:
                            hex_value = match.group(1)
                            state_decimal = int(hex_value, 16)
                            if state_decimal in oca_state_mapping:
                                state_description = oca_state_mapping[state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f'State=0x{hex_value}',
                                    f'State=0x{hex_value} ({state_description})'
                                )
                                changes_made = True

                        err_code_match = re.search(r'ErrCode=0x([0-9A-Fa-f]+)', updated_line)
                        if err_code_match:
                            err_code_hex_value = err_code_match.group(1)
                            err_code_decimal = int(err_code_hex_value, 16)
                            if err_code_decimal in oca_error_code_mapping:
                                error_description = oca_error_code_mapping[err_code_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f'ErrCode=0x{err_code_hex_value}',
                                    f'ErrCode=0x{err_code_hex_value} ({error_description})'
                                )
                                changes_made = True

                    if 'VehicleReadyState' in updated_line:
                        match_from = re.search(r'VehicleReadyState:From=0x([0-9A-Fa-f]+)', updated_line)
                        match_to = re.search(r'To=0x([0-9A-Fa-f]+)', updated_line)

                        if match_from and match_to:
                            from_hex_value = match_from.group(1).lower()
                            to_hex_value = match_to.group(1).lower()

                            # Lookup the hex in the Excel mapping
                            from_string_value = vrs_mapping.get(from_hex_value, 'Unknown')
                            to_string_value = vrs_mapping.get(to_hex_value, 'Unknown')

                            # Replace in the log line and clean data
                            updated_line = updated_line.replace(
                                f'From=0x{from_hex_value }',
                                f'From=0x{from_hex_value} ({from_string_value})'
                            )

                            updated_line = updated_line.replace(
                                f'To=0x{to_hex_value}',
                                f'To=0x{to_hex_value} ({to_string_value})'
                            )

                    if 'VUM:' in updated_line:
                        match = re.search(r'State=0x([0-9A-Fa-f]+)', updated_line)
                        if match:
                            hex_value = match.group(1)
                            state_decimal = int(hex_value, 16)
                            if state_decimal in vum_state_mapping:
                                state_description = vum_state_mapping[state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f':State=0x{hex_value}',
                                    f':State=0x{hex_value} ({state_description})'
                                )
                                changes_made = True

                        changing_state_match = re.search(r'Changing state to 0x([0-9A-Fa-f]+)', updated_line)
                        if changing_state_match:
                            changing_hex_value = changing_state_match.group(1)
                            changing_state_decimal = int(changing_hex_value, 16)
                            if changing_state_decimal in vum_state_mapping:
                                changing_state_description = vum_state_mapping[changing_state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f'Changing state to 0x{changing_hex_value}',
                                    f'Changing state to 0x{changing_hex_value} ({changing_state_description})'
                                )
                                changes_made = True

                        # Process ErrCode matches in the line
                        error_code_matches = re.findall(r'ErrCode=0x([0-9A-Fa-f]+)', updated_line)

                        if error_code_matches:
                            for error_hex_value in error_code_matches:
                                try:
                                    # Convert hexadecimal to decimal
                                    error_decimal = int(error_hex_value, 16)

                                    # Search for matching Dec value in the Excel sheet
                                    error_found_in_excel = False
                                    for row in workbook['VUM'].iter_rows(min_row=99, values_only=True):  # Start from row 77
                                        dec_value = row[1]  # Assuming Dec is in the second column
                                        error_string = row[0]  # Assuming Errors is in the first column

                                        if dec_value == error_decimal:
                                            # Clean the error string before appending
                                            clean_error = clean_error_string(error_string,self)
                                            # Match found, replace the ErrCode part in the log line
                                            updated_line = updated_line.replace(f"ErrCode=0x{error_hex_value}",
                                                                                f"ErrCode=0x{error_hex_value} ({clean_error})")
                                            error_found_in_excel = True
                                            changes_made = True
                                            break

                                except ValueError:
                                    # print(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")
                                    self.log_status(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")

                    if 'FPP:' in updated_line:
                        match = re.search(r'State =0x([0-9A-Fa-f]+)', updated_line)
                        if match:
                            hex_value = match.group(1)
                            state_decimal = int(hex_value, 16)
                            if state_decimal in fpp_state_mapping:
                                state_description = fpp_state_mapping[state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f'State=0x{hex_value}',
                                    f'State=0x{hex_value} ({state_description})'
                                )
                                changes_made = True

                        changing_state_match = re.search(r'Changing state to 0x([0-9A-Fa-f]+)', updated_line)
                        if changing_state_match:
                            changing_hex_value = changing_state_match.group(1)
                            changing_state_decimal = int(changing_hex_value, 16)
                            if changing_state_decimal in fpp_state_mapping:
                                changing_state_description = fpp_state_mapping[changing_state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f'Changing state to 0x{changing_hex_value}',
                                    f'Changing state to 0x{changing_hex_value} ({changing_state_description})'
                                )
                                changes_made = True

                        # Process ErrCode matches in the line
                        error_code_matches = re.findall(r'ErrCode=0x([0-9A-Fa-f]+)', updated_line)

                        if error_code_matches:
                            for error_hex_value in error_code_matches:
                                try:
                                    # Convert hexadecimal to decimal
                                    error_decimal = int(error_hex_value, 16)

                                    # Search for matching Dec value in the Excel sheet
                                    error_found_in_excel = False
                                    for row in workbook['FPP'].iter_rows(min_row=75, values_only=True):  # Start from row 77
                                        dec_value = row[1]  # Assuming Dec is in the second column
                                        error_string = row[0]  # Assuming Errors is in the first column

                                        if dec_value == error_decimal:
                                            # Clean the error string before appending
                                            clean_error = clean_error_string(error_string,self)
                                            # Match found, replace the ErrCode part in the log line
                                            updated_line = updated_line.replace(f"ErrCode=0x{error_hex_value}",
                                                                                f"ErrCode=0x{error_hex_value} ({clean_error})")
                                            error_found_in_excel = True
                                            changes_made = True
                                            break

                                except ValueError:
                                    # print(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")
                                    self.log_status(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")

                    if 'InvMgr:' in updated_line:
                        match = re.search(r'State=0x([0-9A-Fa-f]+)', updated_line)
                        if match:
                            hex_value = match.group(1)
                            state_decimal = int(hex_value, 16)
                            if state_decimal in ia_state_mapping:
                                state_description = ia_state_mapping[state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f':State=0x{hex_value}',
                                    f':State=0x{hex_value} ({state_description})'
                                )
                                changes_made = True

                        changing_state_match = re.search(r'Changing state to 0x([0-9A-Fa-f]+)', updated_line)
                        if changing_state_match:
                            changing_hex_value = changing_state_match.group(1)
                            changing_state_decimal = int(changing_hex_value, 16)
                            if changing_state_decimal in ia_state_mapping:
                                changing_state_description = ia_state_mapping[changing_state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f'Changing state to 0x{changing_hex_value}',
                                    f'Changing state to 0x{changing_hex_value} ({changing_state_description})'
                                )
                                changes_made = True

                        # Process ErrCode matches in the line
                        error_code_matches = re.findall(r'ErrCode=0x([0-9A-Fa-f]+)', updated_line)

                        if error_code_matches:
                            for error_hex_value in error_code_matches:
                                try:
                                    # Convert hexadecimal to decimal
                                    error_decimal = int(error_hex_value, 16)

                                    # Search for matching Dec value in the Excel sheet
                                    error_found_in_excel = False
                                    for row in workbook['IA'].iter_rows(min_row=76, values_only=True):  # Start from row 77
                                        dec_value = row[1]  # Assuming Dec is in the second column
                                        error_string = row[0]  # Assuming Errors is in the first column

                                        if dec_value == error_decimal:
                                            # Clean the error string before appending
                                            clean_error = clean_error_string(error_string,self)
                                            # Match found, replace the ErrCode part in the log line
                                            updated_line = updated_line.replace(f"ErrCode=0x{error_hex_value}",
                                                                                f"ErrCode=0x{error_hex_value} ({clean_error}) ")
                                            error_found_in_excel = True
                                            changes_made = True
                                            break

                                except ValueError:
                                    # print(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")
                                    self.log_status(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")

                    if 'ReturnToCampaign' in updated_line:
                        match_from = re.search(r'ReturnToCampaign:From=0x([0-9A-Fa-f]+)', updated_line)
                        match_to = re.search(r'To=0x([0-9A-Fa-f]+)', updated_line)
                        
                        if match_from and match_to:
                            from_hex_value = normalize_hex(match_from.group(1))
                            to_hex_value = normalize_hex(match_to.group(1))
                            

                            #from_decimal = int(from_hex_value, 16)
                            #to_decimal = int(to_hex_value, 16)

                            from_string_value = rtc_mapping.get(from_hex_value, 'Unknown')
                            to_string_value = rtc_mapping.get(to_hex_value, 'Unknown')

                            updated_line = updated_line.replace(
                                f'From=0x{match_from.group(1)}',
                                f'From=0x{match_from.group(1)} ({from_string_value})'
                            )
                            updated_line = updated_line.replace(
                                f'To=0x{match_to.group(1)}',
                                f'To=0x{match_to.group(1)} ({to_string_value})'
                            )
                    
                    if 'FuiEth:' in updated_line:
                        match = re.search(r'State=0x([0-9A-Fa-f]+)', updated_line)
                        if match:
                            hex_value = match.group(1)
                            state_decimal = int(hex_value, 16)
                            if state_decimal in fui_eth_state_mapping:
                                state_description = fui_eth_state_mapping[state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f':State=0x{hex_value}',
                                    f':State=0x{hex_value} ({state_description})'
                                )
                                changes_made = True

                        changing_state_match = re.search(r'Changing state to 0x([0-9A-Fa-f]+)', updated_line)
                        if changing_state_match:
                            changing_hex_value = changing_state_match.group(1)
                            changing_state_decimal = int(changing_hex_value, 16)
                            if changing_state_decimal in fui_eth_state_mapping:
                                changing_state_description = fui_eth_state_mapping[changing_state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f'Changing state to 0x{changing_hex_value}',
                                    f'Changing state to 0x{changing_hex_value} ({changing_state_description})'
                                )
                                changes_made = True

                        # Process ErrCode matches in the line
                        error_code_matches = re.findall(r'ErrCode=0x([0-9A-Fa-f]+)', updated_line)

                        if error_code_matches:
                            for error_hex_value in error_code_matches:
                                try:
                                    # Convert hexadecimal to decimal
                                    error_decimal = int(error_hex_value, 16)

                                    # Search for matching Dec value in the Excel sheet
                                    error_found_in_excel = False
                                    for row in workbook['FUIETH'].iter_rows(min_row=45, values_only=True):  # Start from row 77
                                        dec_value = row[1]  # Assuming Dec is in the second column
                                        error_string = row[0]  # Assuming Errors is in the first column

                                        if dec_value == error_decimal:
                                            # Clean the error string before appending
                                            clean_error = clean_error_string(error_string,self)
                                            # Match found, replace the ErrCode part in the log line
                                            updated_line = updated_line.replace(f"ErrCode=0x{error_hex_value}",
                                                                                f"ErrCode=0x{error_hex_value} ({clean_error}) ")
                                            error_found_in_excel = True
                                            changes_made = True
                                            break

                                except ValueError:
                                    # print(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")
                                    self.log_status(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")        
                    if 'FuiDual:' in updated_line:
                        match = re.search(r'State=0x([0-9A-Fa-f]+)', updated_line)
                        if match:
                            hex_value = match.group(1)
                            state_decimal = int(hex_value, 16)
                            if state_decimal in fui_dual_state_mapping:
                                state_description = fui_dual_state_mapping[state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f':State=0x{hex_value}',
                                    f':State=0x{hex_value} ({state_description})'
                                )
                                changes_made = True

                        changing_state_match = re.search(r'Changing state to 0x([0-9A-Fa-f]+)', updated_line)
                        if changing_state_match:
                            changing_hex_value = changing_state_match.group(1)
                            changing_state_decimal = int(changing_hex_value, 16)
                            if changing_state_decimal in fui_dual_state_mapping:
                                changing_state_description = fui_dual_state_mapping[changing_state_decimal].rstrip(',')
                                updated_line = updated_line.replace(
                                    f'Changing state to 0x{changing_hex_value}',
                                    f'Changing state to 0x{changing_hex_value} ({changing_state_description})'
                                )
                                changes_made = True

                        # Process ErrCode matches in the line
                        error_code_matches = re.findall(r'ErrCode=0x([0-9A-Fa-f]+)', updated_line)

                        if error_code_matches:
                            for error_hex_value in error_code_matches:
                                try:
                                    # Convert hexadecimal to decimal
                                    error_decimal = int(error_hex_value, 16)

                                    # Search for matching Dec value in the Excel sheet
                                    error_found_in_excel = False
                                    for row in workbook['FUI_DUAL'].iter_rows(min_row=50, values_only=True):  # Start from row 77
                                        dec_value = row[2]  # Assuming Dec is in the second column
                                        error_string = row[1]  # Assuming Errors is in the first column

                                        if dec_value == error_decimal:
                                            # Clean the error string before appending
                                            clean_error = clean_error_string(error_string,self)
                                            # Match found, replace the ErrCode part in the log line
                                            updated_line = updated_line.replace(f"ErrCode=0x{error_hex_value}",
                                                                                f"ErrCode=0x{error_hex_value} ({clean_error}) ")
                                            error_found_in_excel = True
                                            changes_made = True
                                            break

                                except ValueError:
                                    # print(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")
                                    self.log_status(f"Error: Could not convert ErrCode '{error_hex_value}' to decimal.")
                                            


                    modified_log_file.write(updated_line + '\n')


                    if changes_made:
                        # print(f"Success: Modifications were made for line '{line.strip()}'.")
                        self.log_status(f"Success: Modifications were made for line '{line.strip()}'.")

                    else:
                        # print(f"No changes made for line '{line.strip()}'.")
                        self.log_status(f"No changes made for line '{line.strip()}'.")
        print(f"Modified log file saved at {output_file_path}.")
        # self.log_status(f"Modified log file saved at {output_file_path}.")

    except FileNotFoundError:
        # print(f"Error: Log file not found at {log_file_path}")
        self.log_status(f"Error: Log file not found at {log_file_path}")

    except Exception as e:
        # print(f"Error: {str(e)}")
        self.log_status(f"Error: {str(e)}")

def get_oca_state_and_error_mapping(excel_file, sheet_name,self):

    try:
        workbook = openpyxl.load_workbook(excel_file)
    except FileNotFoundError:
        #print(f"Error: Excel file not found at {excel_file}")
        self.log_status(f"Error: Excel file not found at {excel_file}")
        return {}, {}

    if sheet_name not in workbook.sheetnames:
        #print(f"Error: Sheet '{sheet_name}' not found in Excel file")
        self.log_status(f"Error: Sheet '{sheet_name}' not found in Excel file")
        return {}, {}

    sheet = workbook[sheet_name]
    oca_state_mapping = {}
    oca_error_code_mapping = {}

    # State mapping (rows 2 to 25)
    for row in range(2, 25):
        dec_value_cell = sheet.cell(row=row, column=2).value
        state_string_cell = sheet.cell(row=row, column=1).value

        if dec_value_cell is not None and state_string_cell is not None:
            if isinstance(dec_value_cell, (int, float)):
                cleaned_state_string = re.sub(r'\s*///<.*', '', state_string_cell.strip())
                oca_state_mapping[int(dec_value_cell)] = cleaned_state_string
            else:
                # print(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")
                self.log_status(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")

    # Error code mapping (rows 26 and beyond)
    for row in range(26, sheet.max_row + 1):
        dec_value_cell = sheet.cell(row=row, column=2).value
        error_string_cell = sheet.cell(row=row, column=1).value

        if dec_value_cell is not None and error_string_cell is not None:
            if isinstance(dec_value_cell, (int, float)):
                cleaned_error_string = re.sub(r'\s*///<.*', '', error_string_cell.strip())
                oca_error_code_mapping[int(dec_value_cell)] = cleaned_error_string
            else:
                # print(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")
                self.log_status(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")

    return oca_state_mapping, oca_error_code_mapping

def extract_hex_value(line, keyword):
    try:
        start_index = line.index(f'{keyword}=0x') + len(f'{keyword}=0x')

        hex_value = ''

        while start_index < len(line) and (line[start_index].isdigit() or line[start_index].lower() in 'abcdef'):
            hex_value += line[start_index]

            start_index += 1

        return int(hex_value, 16) if hex_value else None

    except ValueError:
        return None

def get_fota_stage_mapping(excel_file, sheet_name,self):
    workbook = openpyxl.load_workbook(excel_file)

    if sheet_name not in workbook.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' does not exist in the Excel file.")

    sheet = workbook[sheet_name]
    fota_stage_mapping = {}

    for row in range(2, sheet.max_row + 1):
        fota_stage_cell = sheet.cell(row=row, column=2).value
        dec_value_cell = sheet.cell(row=row, column=3).value

        if fota_stage_cell is not None and dec_value_cell is not None:
            fota_stage = fota_stage_cell.strip().rstrip(',')

            if isinstance(dec_value_cell, (int, float)):
                fota_stage_mapping[int(dec_value_cell)] = fota_stage
            else:
                # print(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")
                self.log_status(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")

        else:
            # print(f"Row {row}: Empty cell detected; FOTA Stage: {fota_stage_cell}, Dec Value: {dec_value_cell}")
            self.log_status(f"Row {row}: Empty cell detected; FOTA Stage: {fota_stage_cell}, Dec Value: {dec_value_cell}")

    return fota_stage_mapping

def get_fota_last_error_mapping(excel_file, sheet_name,self):
    try:
        workbook = openpyxl.load_workbook(excel_file)
    except FileNotFoundError:
        #print(f"Error: Excel file not found at {excel_file}")
        self.log_status(f"Error: Excel file not found at {excel_file}")
        return {}

    if sheet_name not in workbook.sheetnames:
        #print(f"Error: Sheet '{sheet_name}' not found in Excel file")
        self.log_status(f"Error: Sheet '{sheet_name}' not found in Excel file")
        return {}

    sheet = workbook[sheet_name]
    error_mapping = {}

    # Populate the mapping from column B (decimal) to column C (string)
    for row in range(2, sheet.max_row + 1):
        dec_value_cell = sheet.cell(row=row, column=2).value
        string_value_cell = sheet.cell(row=row, column=3).value

        if dec_value_cell is not None and string_value_cell is not None:
            if isinstance(dec_value_cell, (int, float)):
                # Clean the string value by removing everything after the first comma
                cleaned_string = string_value_cell.split(',')[0].strip()

                error_mapping[dec_value_cell] = cleaned_string

    return error_mapping

def get_VRS_error_mapping(excel_file, sheet_name,self):
    try:
        workbook = openpyxl.load_workbook(excel_file)
    except FileNotFoundError:
        #print(f"Error: Excel file not found at {excel_file}")
        self.log_status(f"Error: Excel file not found at {excel_file}")
        return {}

    if sheet_name not in workbook.sheetnames:
        # print(f"Error : Sheet '{sheet_name}' not found in Excel file")
        self.log_status(f"Error : Sheet '{sheet_name}' not found in Excel file")
        return {}

    sheet = workbook[sheet_name]
    error_mapping = {}

    # Populate the mapping from column 2 (hex) to column 3 (string)
    for row in range(2, sheet.max_row + 1):
        hex_value_cell = sheet.cell(row=row, column=2).value
        string_value_cell = sheet.cell(row=row, column=3).value

        if hex_value_cell is not None and string_value_cell is not None:
            # Convert the hex value to a string to avoid attribute errors
            hex_value = str(hex_value_cell).strip().lower().replace('0x', '')

            cleaned_string = string_value_cell.split(',')[0].strip()

            error_mapping[hex_value] = cleaned_string

    return error_mapping

def get_vum_state_mapping(excel_file, sheet_name,self):
    try:
        workbook = openpyxl.load_workbook(excel_file)
    except FileNotFoundError:
        #print(f"Error: Excel file not found at {excel_file}")
        self.log_status(f"Error: Excel file not found at {excel_file}")
        return {}

    if sheet_name not in workbook.sheetnames:
        #print(f"Error: Sheet '{sheet_name}' not found in Excel file")
        self.log_status(f"Error: Sheet '{sheet_name}' not found in Excel file")
        return {}

    sheet = workbook[sheet_name]
    state_mapping = {}

    for row in range(1, 70):
        dec_value_cell = sheet.cell(row=row, column=2).value
        state_string_cell = sheet.cell(row=row, column=1).value

        if dec_value_cell is not None and state_string_cell is not None:
            if isinstance(dec_value_cell, (int, float)):
                cleaned_state_string = re.sub(r'\s*///<.*', '', state_string_cell.strip())
                state_mapping[int(dec_value_cell)] = cleaned_state_string
            else:
                # print(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")
                self.log_status(f"Row {row}: Dec Value is not an integer or float: '{dec_value_cell}'")

    return state_mapping


def normalize_hex(hex_value):
    """ Remove '0x' and leading zeros, convert to lowercase. """
    return hex_value.lower().replace('0x', '').lstrip('0') or '0'

def get_rtc_mapping(excel_file, sheet_name,self):
    try:
        workbook = openpyxl.load_workbook(excel_file)
    except FileNotFoundError:
        #print(f"Error: Excel file not found at {excel_file}")
        self.log_status(f"Error: Excel file not found at {excel_file}")
        return {}

    if sheet_name not in workbook.sheetnames:
        #print(f"Error: Sheet '{sheet_name}' not found in Excel file")
        self.log_status(f"Error: Sheet '{sheet_name}' not found in Excel file")
        return {}
    
    sheet = workbook[sheet_name]
    rtc_mapping = {}
    
    # Populate the mapping from column 2 (hex) to column 3 (string)
    for row in range(2, sheet.max_row + 1):
        hex_value_cell = sheet.cell(row=row, column=2).value
        string_value_cell = sheet.cell(row=row, column=3).value

        if hex_value_cell is not None and string_value_cell is not None:
            hex_value = normalize_hex(str(hex_value_cell))
            cleaned_string = string_value_cell.split(',')[0].strip()
            rtc_mapping[hex_value] = cleaned_string

    return rtc_mapping

class Tool2Interface(ttk.Frame, BaseToolInterface):
    def __init__(self, parent):
        super().__init__(parent)
        self.log_files = []
        self.drawio_files = []
        
        # Configure layout to match Tool 1
        self.left_panel = ttk.Frame(self, width=150, style='LeftPanel.TFrame')
        self.left_panel.pack(side='left', fill='y')
        self.left_panel.pack_propagate(False)
        
        main_content = ttk.Frame(self)
        main_content.pack(side='right', expand=True, fill='both')
        
        self.add_logo_copyright(main_content)
        self.create_file_interface(main_content)
        self.configure_styles()
        # Add log file selection
        self.log_file_paths = tk.StringVar()
        self.drawio_file_paths = tk.StringVar()

    def configure_styles(self):
        style = ttk.Style()
        style.configure('LeftPanel.TFrame', background='#f0f0f0')

    def create_file_interface(self, parent):
        # Main content area
        content_frame = ttk.Frame(parent)
        content_frame.pack(fill='both', expand=True, padx=5, pady=5)

        # File type 1 section
        type1_frame = ttk.Frame(content_frame)
        type1_frame.pack(fill='x', pady=3)
        
        # Add heading for Type 1 files
        ttk.Label(type1_frame, text="Select log files", style='Heading.TLabel')\
            .pack(fill='x', pady=(0, 2))
        
        # Browse button and file list
        browse_frame = ttk.Frame(type1_frame)
        browse_frame.pack(fill='x', pady=(0, 10))
        
        ttk.Button(browse_frame, text="Browse log files", command=self.select_log_files, width=20)\
            .pack(side='left', padx=2)

        # File list with scrollbars
        list_frame = ttk.Frame(type1_frame)
        list_frame.pack(fill='both', expand=True)
        
        self.type1_list = tk.Listbox(
            list_frame,
            height=2,
            selectmode=tk.EXTENDED,
            font=('Arial', 9)
        )

        scroll_y = ttk.Scrollbar(list_frame, orient='vertical', command=self.type1_list.yview)
        scroll_x = ttk.Scrollbar(list_frame, orient='horizontal', command=self.type1_list.xview)
        
        self.type1_list.config(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        
        self.type1_list.grid(row=0, column=0, sticky='nsew')
        scroll_y.grid(row=0, column=1, sticky='ns')
        scroll_x.grid(row=1, column=0, sticky='ew')
        
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)

        # File type 2 section
        type2_frame = ttk.Frame(content_frame)
        type2_frame.pack(fill='x', pady=3)
        
        # Add heading for Type 2 files
        ttk.Label(type2_frame, text="Select .drawio Files", style='Heading.TLabel')\
            .pack(fill='x', pady=(0, 2))
        
        # Browse button and file list
        browse_frame2 = ttk.Frame(type2_frame)
        browse_frame2.pack(fill='x', pady=(0, 10))
        
        ttk.Button(browse_frame2, text="Browse .drawio Files", command=self.select_drawio_files, width=20)\
            .pack(side='left', padx=2)

        # File list with scrollbars
        list_frame2 = ttk.Frame(type2_frame)
        list_frame2.pack(fill='both', expand=True)
        
        self.type2_list = tk.Listbox(
            list_frame2,
            height=2,
            selectmode=tk.EXTENDED,
            font=('Arial', 9)
        )
        scroll_y2 = ttk.Scrollbar(list_frame2, orient='vertical', command=self.type2_list.yview)
        scroll_x2 = ttk.Scrollbar(list_frame2, orient='horizontal', command=self.type2_list.xview)
        
        self.type2_list.config(yscrollcommand=scroll_y2.set, xscrollcommand=scroll_x2.set)
        
        self.type2_list.grid(row=0, column=0, sticky='nsew')
        scroll_y2.grid(row=0, column=1, sticky='ns')
        scroll_x2.grid(row=1, column=0, sticky='ew')
        
        list_frame2.columnconfigure(0, weight=1)
        list_frame2.rowconfigure(0, weight=1)

        # Process and Clear buttons
        button_frame = ttk.Frame(content_frame)
        button_frame.pack(fill='x', pady=10)
        
        # Center the process button
        button_frame.columnconfigure(0, weight=1)
        button_frame.columnconfigure(1, weight=0)
        button_frame.columnconfigure(2, weight=1)
        
        ttk.Button(button_frame, text="Process Logs", command=self.start_process, width=15)\
            .grid(row=0, column=1, padx=5)
        ttk.Button(button_frame, text="Clear", command=self.clear_files, width=15)\
            .grid(row=0, column=2, padx=5, sticky='e')
        
    def clear_files(self):
        """Clear selected files and reset the interface."""
        self.selected_pcapng_file = None
        self.file_list.delete(0, tk.END)
        self.log_status("Cleared all selected files")
        self.reset_progress()

    def reset_progress(self):
        """Reset the progress bar and status label to initial state."""
        self.progress_bar['value'] = 0
        self.progress_bar.configure(style='Red.Horizontal.TProgressbar')  # Reset to initial color
        self.status_label.config(text="Status: Ready")
        self.update_idletasks()  # Force update the GUI



    def select_log_files(self):
        """Select multiple log files and update Listbox"""
        file_paths = filedialog.askopenfilenames(
            title="Select Log Files",
            filetypes=[("Log files", "*.log")]
        )
        if file_paths:
            self.log_files = list(file_paths)
            self.type1_list.delete(0, tk.END)
            for file in self.log_files:
                self.type1_list.insert(tk.END, os.path.basename(file))
            self.log_status(f"Selected {len(self.log_files)} log files")
        else:
            self.log_status("No log files selected")

    def select_drawio_files(self):
        """Select multiple .drawio files and update Listbox"""
        file_paths = filedialog.askopenfilenames(
            title="Select Drawio Files",
            filetypes=[("Drawio files", "*.drawio")]
        )
        if file_paths:
            self.drawio_files = list(file_paths)
            self.type2_list.delete(0, tk.END)
            for file in self.drawio_files:
                self.type2_list.insert(tk.END, os.path.basename(file))
            self.log_status(f"Selected {len(self.drawio_files)} drawio files")
        else:
            self.log_status("No drawio files selected")

    def start_process(self):
        """Start processing selected files"""
        # Use the instance variables directly
        if not self.log_files or not self.drawio_files:
            error_msg = ("Select both file types!" if not self.log_files and not self.drawio_files
                        else "Missing log files!" if not self.log_files
                        else "Missing drawio files!")
            self.log_status(f"Error: {error_msg}")
            messagebox.showerror("Error", error_msg, parent=self)
            return
        
        try:
            self.process_files(self.log_files, self.drawio_files)
        except Exception as e:
            self.log_status(f"Error: {str(e)}")
            messagebox.showerror("Error", str(e), parent=self)

    def clear_files(self):
        """Clear both file lists"""
        self.log_files.clear()
        self.drawio_files.clear()
        self.type1_list.delete(0, tk.END)
        self.type2_list.delete(0, tk.END)
        self.log_status("Cleared all file selections")

    def parse_log_file(self, log_file_path):
        """Parse a log file and return the line numbers and decimal values."""
        fota_stage_entries = []
        with open(log_file_path, 'r') as log_file:
            for line_number, line in enumerate(log_file, start=1):
                if ':FotaStage:' in line:
                    from_match = re.search(r'From=(0x[0-9A-Fa-f]+)', line)
                    to_match = re.search(r'To=(0x[0-9A-Fa-f]+)', line)
                    if from_match and to_match:
                        from_dec = int(from_match.group(1), 16)
                        to_dec = int(to_match.group(1), 16 )
                        fota_stage_entries.append((line_number, from_dec, to_dec))
        return fota_stage_entries

    def apply_unique_color(self, cell, color_index):
        """Apply a unique color based on index."""
        colors = ["yellow", "lightgreen", "lightblue", "lightcoral", "orange"]
        color = colors[color_index % len(colors)]
        current_style = cell.get('style', '')
        new_style = f"{current_style};fillColor={color};strokeColor=black;"
        cell.set('style', new_style)

    def update_drawio(self, file_path, fota_stage_entries):
        """Update the .drawio file with colors and connectors based on FOTA entries."""
        with open(file_path, 'r') as f:
            xml_data = f.read()
        root = ET.fromstring(xml_data)

        for index, (line_number, from_dec, to_dec) in enumerate(fota_stage_entries):
            from_cell = self.find_cell_by_dec(root, from_dec)
            to_cell = self.find_cell_by_dec(root, to_dec)
            if from_cell:
                self.apply_unique_color(from_cell, index)
            if to_cell:
                self.apply_unique_color(to_cell, index)
            if from_cell and to_cell:
                self.create_arrow_connector(root, from_cell, to_cell)

        output_file_path = file_path.replace('.drawio', '_output.drawio')
        with open(output_file_path, 'w') as f:
            f.write(ET.tostring(root, encoding='unicode'))
        print(f"Updates applied to: {output_file_path}")
        return output_file_path

    def find_cell_by_dec(self, root, dec_value):
        """Finds a cell element in the .drawio XML for a specific decimal value."""
        for cell in root.findall('.//mxCell'):
            cell_value = cell.get('value')
            if cell_value:
                match = re.search(r'Dec=(\d+)', cell_value)
                if match and int(match.group(1)) == dec_value:
                    return cell
        return None

    def create_arrow_connector(self, root, from_cell, to_cell):
        """Creates a connector with thicker blue lines, avoiding text overlap."""
        new_connector = ET.Element('mxCell')
        new_connector.set('id', f'connector-{from_cell.get("id")}-{to_cell.get("id")}')
        new_connector.set('edge', '1')
        new_connector.set('parent', 'WIyWlLk6GJQsqaUBKTNV-1')
        
        exitX, entryX, exitY, entryY = self.calculate_connector_geometry(from_cell, to_cell)

        # Apply a slight random offset to avoid overlap
        exitX += random.uniform(-0.05, 0.05)
        entryX += random.uniform(-0.05, 0.05)

        new_connector.set('style', f'edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=blue;strokeWidth=4;'
                                    f'exitX={exitX};exitY={exitY};entryX={entryX};entryY={entryY};'
                                    'endArrow=block;endFill=1;')
        new_connector.set('source', from_cell.get('id'))
        new_connector.set('target', to_cell.get('id'))
        ET.SubElement(new_connector, 'mxGeometry', relative='1', **{'as': 'geometry'})
        root.find('.//root').append(new_connector)

    def calculate_connector_geometry(self, from_cell, to_cell):
        """Calculate connector exit and entry points."""
        from_geometry = from_cell.find('./mxGeometry')
        to_geometry = to_cell.find('./mxGeometry')
        from_x, from_y = float(from_geometry.get('x')), float(from_geometry.get('y'))
        from_width, from_height = float(from_geometry.get('width')), float(from_geometry.get('height'))
        to_x, to_y = float(to_geometry.get('x')), float(to_geometry.get('y'))
        to_width, to_height = float(to_geometry.get('width')), float(to_geometry.get('height'))
        
        exitX = (from_x + from_width / 2) / (from_x + from_width + to_x + to_width)
        entryX = (to_x + to_width / 2) / (from_x + from_width + to_x + to_width)
        if from_y + from_height < to_y:
            exitY, entryY = 1, 0
        elif from_y > to_y + to_height:
            exitY, entryY = 0, 1
        else:
            exitY, entryY = 0.5, 0.5

        return exitX, entryX, exitY, entryY
    

    def process_files(self, log_files, drawio_files):
        """Process multiple log files with multiple drawio files."""
        # self.status_label.config(text="Processing...")  # Update status label
        self.log_status("Processing...")
        # self.update_idletasks()  # Refresh the UI to show the status

        for log_file in log_files:
            fota_stage_entries = self.parse_log_file(log_file)
            for drawio_file in drawio_files:
                output_path = self.update_drawio(drawio_file, fota_stage_entries)
                os.startfile(output_path)

        # self.status_label.config(text="Process Complete")  # Update status label after processing
        self.log_status("Processing...")
        messagebox.showinfo("Process Complete", "All output files have been generated and opened.")
class HelpWindow:
    def __init__(self, parent):
        self.parent = parent
        self.window = None
        self.active = False

    def show(self):
        if not self.active:
            self.active = True
            self.window = tk.Toplevel(self.parent)
            self.window.title("Help Documentation")
            self.window.geometry("800x600")

            # Set the icon for the help window
            try:
                self.window.iconbitmap('APP_icon.ico')  # Set the same icon as the main window
            except Exception as e:
                print(f"Error setting icon for help window: {e}")

            # Create a frame for the Treeview (headings)
            tree_frame = ttk.Frame(self.window)
            tree_frame.pack(side="left", fill="y", padx=10, pady=10)

            # Create a Treeview for collapsible headings
            self.tree = ttk.Treeview(tree_frame, selectmode="browse")
            self.tree.pack(fill="y", expand=True)

            # Add headings
            self.tree.heading("#0", text="FOTA Application Help Guide", anchor="w")

            # Add sections
            tool1_id = self.tree.insert("", "end", text="Tool 1: FOTA Log Analyzer", open=False)
            vdm_id = self.tree.insert("", "end", text="Tool 2: VDM Log Tool", open=False)
            report_id = self.tree.insert("", "end", text="Report Issue", open=False)
            general_id = self.tree.insert("", "end", text="General Notes", open=False)

            # Bind click event to display content
            self.tree.bind("<<TreeviewSelect>>", self.on_tree_select)

            # Create a frame for the text area (content)
            text_frame = ttk.Frame(self.window)
            text_frame.pack(side="right", fill="both", expand=True, padx=10, pady=10)

            # Create a text area to display detailed content
            self.text_area = scrolledtext.ScrolledText(
                text_frame,
                wrap=tk.WORD,
                font=('Arial', 10),
                bg='#f8f9fa',
                padx=10,
                pady=10
            )
            self.text_area.pack(fill="both", expand=True)

            # Add a close button
            close_button = ttk.Button(self.window, text="Close", command=self.close)
            close_button.pack(side="bottom", pady=10)

    def on_tree_select(self, event):
        """Handle selection of a heading in the Treeview."""
        selected_item = self.tree.selection()
        if selected_item:
            item_text = self.tree.item(selected_item, "text")

            # Clear the text area
            self.text_area.config(state="normal")
            self.text_area.delete(1.0, tk.END)

            # Display the corresponding content
            if item_text == "Tool 1: FOTA Log Analyzer":
                self.display_tool1_content()
            elif item_text == "Tool 2: VDM Log Tool":
                self.display_vdm_content()
            elif item_text == "Report Issue":
                self.display_report_content()
            elif item_text == "General Notes":
                self.display_general_content()

            # Disable editing of the text area
            self.text_area.config(state="disabled")

    def display_tool1_content(self):
        """Display content for Tool 1: FOTA Log Analyzer."""
        content = """
        Purpose:
        - Analyze FOTA (Firmware Over-The-Air) log files and convert hexadecimal values into human-readable strings using an Excel mapping file.

        Steps:
        1. Click "Browse" to select one or more log files (.log) for analysis.
        2. Click "Process" to start the analysis.
        3. The tool will generate a new log file with converted values and save it in the same directory as the input log file.

        Expected Output:
        - A new log file with the suffix "_Log_String_Converted_Data.log" will be created.
        - The status terminal will display the progress and any errors encountered.

        Possible Errors:
        - "No files selected": Ensure you have selected at least one log file.
        - "Error processing file": Check the log file format and ensure it matches the expected structure.
        """
        self.text_area.insert(tk.END, content)

    def display_vdm_content(self):
        """Display content for Tool 2: VDM Log Tool."""
        content = """
        Purpose:
        - Analyze VDM logs extracted from .pcapng files and display filtered events and conditions.

        Steps:
        1. Click "Browse" to select a .pcapng file.
        2. Click "Process" to extract and analyze the VDM logs.
        3. The tool will generate two tables:
           - Filtered Events: Displays event names and line numbers.
           - Conditions Check: Displays the status of event conditions and variables.
        4. Double-click on a line number to open the log file in Notepad++ at that line.
        5. Right-click on an event to view associated variables.

        Expected Output:
        - A new log file with the suffix "_stream_<index>_temp_logs_snapshot-vdm_log_1_updated.txt" will be created.
        - Two tables will be displayed:
           - Filtered Events: Lists events and their line numbers.
           - Conditions Check: Lists event conditions and their status (Complete/Not Complete).

        Possible Errors:
        - "No UDP stream index found": Ensure the .pcapng file contains valid UDP streams.
        - "Notepad++ not found": Ensure Notepad++ is installed and accessible.
        - "Error processing file": Check the .pcapng file format and ensure it contains valid VDM logs.
        """
        self.text_area.insert(tk.END, content)

    def display_report_content(self):
        """Display content for Report Issue."""
        content = """
        Purpose:
        - Report any issues or bugs encountered while using the tool.

        Steps:
        1. Click "Report Issue" from the menu bar.
        2. Describe the issue in the text box provided.
        3. Click "Send Mail" to send the issue report via email.
        """
        self.text_area.insert(tk.END, content)

    def display_general_content(self):
        """Display content for General Notes."""
        content = """
        General Notes:
        - Check the status terminal for real-time updates and error messages.
        - Use the "Clear" button to reset the interface and start over.
        """
        self.text_area.insert(tk.END, content)

    def close(self):
        if self.active:
            self.active = False
            self.window.destroy()
            self.parent.focus_set()


class MainApplication(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("FOTA LOG ANALYZER")
        self.center_window(800, 600)
        self.attributes('-disabled', True)  # Freeze main window
        self.create_splash()
        self.after(2000, self.show_main_interface)
        self.help_window = HelpWindow(self)
        self.create_menu()

    def create_menu(self):
        menu_bar = tk.Menu(self)
        menu_bar.add_command(label="Help", command=self.help_window.show)
        menu_bar.add_command(label="Report Issue", command=self.report_issue)  # Add Report Issue button
        menu_bar.add_command(label="Close", command=self.quit)
        self.config(menu=menu_bar)

    def report_issue(self):
        """Open a dialog to report an issue with a larger text box."""
    
        issue_window = Toplevel(self)
        issue_window.title("Report Issue")
        issue_window.geometry("400x300")

        # Set the icon for the issue window
        try:
            issue_window.iconbitmap('APP_icon.ico')  # Set the same icon as the main window
        except Exception as e:
            print(f"Error setting icon for issue window: {e}")

        Label(issue_window, text="Please describe the issue:", font=("Arial", 12)).pack(pady=5)

        text_box = Text(issue_window, height=10, width=50)
        text_box.pack(padx=10, pady=5)

        send_button = Button(issue_window, text="Send Mail", command=lambda: self.send_email(text_box.get("1.0", tk.END).strip()))
        send_button.pack(pady=10)

        issue_window.transient(self)
        issue_window.grab_set()
        self.wait_window(issue_window)

    def send_email(self, issue_description):
        """Send an email with the issue description using Outlook."""
        subject = "FOTA LOG ANALYSER TOOL - Report Issue"
        to_email = "mary.jenniferj@in.bosch.com"

        # Fetch the user's email from git config
        try:
            user_email = subprocess.check_output(
                ["git", "config", "--global", "user.email"],
                universal_newlines=True
            ).strip()
        except Exception as e:
            self.log_status(f"Error fetching email: {str(e)}")
            return

        try:
            # Create Outlook application instance
            outlook = win32.Dispatch('Outlook.Application')
            mail = outlook.CreateItem(0)  # 0 = olMailItem

            # Set email properties
            mail.Subject = subject
            mail.Body = issue_description + f"\n\nFrom: {user_email}"
            mail.To = to_email

            # Send the email
            mail.Send()
            self.log_status("Issue reported successfully.")
            messagebox.showinfo("Success", "Issue reported successfully.")
        except Exception as e:
            self.log_status(f"Error sending email: {str(e)}")
            messagebox.showerror("Error", f"Failed to send email: {str(e)}")

    def log_status(self, message):
        """Log status messages to the terminal."""
        print(message)  # Replace with your logging mechanism

    def center_window(self, width, height):
        """Center the main window on screen"""
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.geometry(f"{width}x{height}+{x}+{y}")
        self.update_idletasks()  # Force position update

    def create_splash(self):
        """Create centered welcome page"""
        self.splash = tk.Toplevel(self)
        self.splash.overrideredirect(True)
        
        # Set splash size and center it
        splash_width = 750
        splash_height = 450
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = (screen_width - splash_width) // 2
        y = (screen_height - splash_height) // 2
        self.splash.geometry(f"{splash_width}x{splash_height}+{x}+{y}")
        
        # Visual elements
        try:
            self.splash_image = ImageTk.PhotoImage(
                Image.open("welcome.png").resize((splash_width, splash_height), Image.LANCZOS))
            tk.Label(self.splash, image=self.splash_image).pack()
        except Exception as e:
            tk.Label(self.splash, text="Welcome Screen", 
                    font=('Arial', 24), bg='white').pack(expand=True)
        
        # Input lock
        self.splash.grab_set()
        self.splash.attributes('-topmost', True)

    def show_main_interface(self):
        """Activate main window"""
        self.attributes('-disabled', False)
        self.splash.destroy()
        self.focus_force()
        
        # Initialize your main interface components here
        self.configure_styles()
        self.notebook = ttk.Notebook(self)
        
        self.tool1 = Tool1Interface(self.notebook)
        self.tool2 = Tool2Interface(self.notebook)
        self.tool3 = VDMLogsInterface(self.notebook)
        
        self.notebook.add(self.tool1, text="FOTA Log Analyzer")
        self.notebook.add(self.tool3, text="VDM Logs")  # Add the new tab to the notebook
        #self.notebook.add(self.tool2, text="Multi-File FOTA Stage Automation")
        
        self.notebook.pack(expand=True, fill='both')
        close_btn = ttk.Button(self, text="Close", command=self.quit)
        close_btn.pack(side="bottom", pady=10, anchor="e")
        
        self.help_window = HelpWindow(self)
        self.create_menu()
        self.bind("<F1>", lambda e: self.help_window.show())

        try:
            self.iconbitmap('APP_icon.ico')
        except Exception as e:
            print(f"Icon error: {str(e)}. Using default icon.")

    def configure_styles(self):
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('TNotebook', background='#ffffff')
        style.configure('TNotebook.Tab', font=('Arial', 10), padding=(10, 5))
        style.configure('Heading.TLabel', font=('Arial', 10, 'bold'), padding=(0, 5, 0, 2))
        style.map('TNotebook.Tab', 
                background=[('selected', '#ffffff'), ('!selected', '#f0f0f0')])
    

import os
import re
import time
import threading
import subprocess
import pandas as pd
from tkinter import Toplevel, messagebox, filedialog, StringVar
from tkinter import ttk
import tkinter as tk

import os
import re
import subprocess
import threading
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, StringVar, Toplevel
import pandas as pd
# Replace your VDMLogsInterface with this version

class VDMLogsInterface(ttk.Frame, BaseToolInterface):
    def __init__(self, parent):
        super().__init__(parent)
        self.selected_pcapng_file = None
        self.selected_vdm_txt_file = None
        self.processing = False

        # Layout
        self.left_panel = ttk.Frame(self, width=150, style='LeftPanel.TFrame')
        self.left_panel.pack(side='left', fill='y')
        self.left_panel.pack_propagate(False)
        main_content = ttk.Frame(self)
        main_content.pack(side='right', expand=True, fill='both')

        self.add_logo_copyright(main_content)
        self.create_options()
        self.create_file_interface(main_content)
        self.configure_styles()

    def configure_styles(self):
        style = ttk.Style()
        style.configure('LeftPanel.TFrame', background='#f0f0f0')
        style.configure('Option.TButton', width=15, font=('Arial', 10), padding=5)
        style.configure('Active.TButton', background='#d1e7ff')
        style.configure('Heading.TLabel', font=('Arial', 10, 'bold'), padding=(0, 5, 0, 2))
        style.configure('Status.TLabel', font=('Arial', 10), foreground='blue')
        style.configure('Red.Horizontal.TProgressbar', background='red')
        style.configure('Orange.Horizontal.TProgressbar', background='orange')
        style.configure("Green.Horizontal.TProgressbar", foreground="green", background="green")
        style.configure('ProcessButton.Default.TButton', background='light blue', font=('Arial', 10), padding=5)
        style.configure('ProcessButton.Processing.TButton', background='light green', font=('Arial', 10), padding=5)
        style.configure('Custom.Horizontal.TProgressbar', thickness=5)

    def create_options(self):
        options_frame = ttk.Frame(self.left_panel)
        options_frame.pack(pady=10, fill='x')
        options = [("VDM Logs", 'A')]
        self.buttons = {}
        for text, key in options:
            btn = ttk.Button(
                options_frame,
                text=text,
                command=lambda k=key: self.show_content(k),
                style='Option.TButton'
            )
            btn.pack(pady=3, fill='x')
            self.buttons[key] = btn

    def show_content(self, option):
        if hasattr(self, 'current_option') and self.current_option:
            self.buttons[self.current_option].configure(style='Option.TButton')
        self.buttons[option].configure(style='Active.TButton')
        self.current_option = option
        self.log_status(f"Switched to VDM Logs Analysis")

    def create_file_interface(self, parent):
        content_frame = ttk.Frame(parent)
        content_frame.pack(fill='both', expand=True, padx=5, pady=5)
        ttk.Label(content_frame, text="Select .pcapng or VDM Log File", style='Heading.TLabel')\
            .pack(fill='x', pady=(0, 5))
        browse_frame = ttk.Frame(content_frame)
        browse_frame.pack(fill='x', pady=(0, 10))
        ttk.Button(browse_frame, text="Browse .pcapng", command=self.browse_pcapng_files, width=15)\
            .pack(side='left', padx=2)
        ttk.Button(browse_frame, text="Browse VDM Log (.txt)", command=self.browse_vdm_txt_file, width=20)\
            .pack(side='left', padx=2)
        list_frame = ttk.Frame(content_frame)
        list_frame.pack(fill='both', expand=True)
        self.file_list = tk.Listbox(
            list_frame,
            height=6,
            selectmode=tk.EXTENDED,
            font=('Arial', 9)
        )
        scroll_y = ttk.Scrollbar(list_frame, orient='vertical', command=self.file_list.yview)
        scroll_x = ttk.Scrollbar(list_frame, orient='horizontal', command=self.file_list.xview)
        self.file_list.config(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        self.file_list.grid(row=0, column=0, sticky='nsew')
        scroll_y.grid(row=0, column=1, sticky='ns')
        scroll_x.grid(row=1, column=0, sticky='ew')
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)
        button_frame = ttk.Frame(content_frame)
        button_frame.pack(fill='x', pady=10)
        button_frame.columnconfigure(0, weight=1)
        button_frame.columnconfigure(1, weight=0)
        button_frame.columnconfigure(2, weight=1)
        self.process_button = ttk.Button(
            button_frame,
            text="Process",
            command=self.process_file,
            style='ProcessButton.Default.TButton',
            width=15
        )
        self.process_button.grid(row=0, column=1, padx=5)
        ttk.Button(button_frame, text="Clear Files", command=self.clear_files, width=15)\
            .grid(row=0, column=2, padx=5, sticky='e')
        self.progress_bar = ttk.Progressbar(
            content_frame,
            orient="horizontal",
            length=150,
            style='Green.Horizontal.TProgressbar',
            mode="determinate"
        )
        self.progress_bar.pack(pady=10, fill='x')
        self.status_label = ttk.Label(content_frame, text="Status: Ready", style='Status.TLabel')
        self.status_label.pack(pady=5, fill='x')

    def browse_pcapng_files(self):
        self.reset_progress()
        file = filedialog.askopenfilename(title="Select .pcapng File", filetypes=[("PCAPNG Files", "*.pcapng")])
        if file:
            self.selected_pcapng_file = file
            self.selected_vdm_txt_file = None
            self.file_list.delete(0, tk.END)
            self.file_list.insert(tk.END, os.path.basename(file))
            self.log_status(f"Selected .pcapng file: {os.path.basename(file)}")
        else:
            self.log_status("No file selected")

    def browse_vdm_txt_file(self):
        self.reset_progress()
        file = filedialog.askopenfilename(title="Select VDM Log File", filetypes=[("Text Files", "*.txt")])
        if file:
            self.selected_vdm_txt_file = file
            self.selected_pcapng_file = None
            self.file_list.delete(0, tk.END)
            self.file_list.insert(tk.END, os.path.basename(file))
            self.log_status(f"Selected VDM log file: {os.path.basename(file)}")
        else:
            self.log_status("No VDM log file selected")

    def process_file(self):
        if self.selected_vdm_txt_file:
            threading.Thread(target=self.process_vdm_txt_file).start()
        elif self.selected_pcapng_file:
            threading.Thread(target=self.process_pcapng_file).start()
        else:
            messagebox.showerror("Error", "No file selected!", parent=self)

    def process_vdm_txt_file(self):
        self.processing = True
        self.process_button.configure(text="Processing")
        self.log_status("Processing VDM log file...")

        excel_file = self.find_excel_file()
        if not excel_file:
            self.log_status("Excel mapping file not found!")
            return

        vdm_map = self.get_vdm_state_mapping(excel_file)
        out_path = self.selected_vdm_txt_file.replace(".txt", "_converted.txt")
        hex_found = False

        with open(self.selected_vdm_txt_file, "r", encoding="utf-8") as fin, open(out_path, "w", encoding="utf-8") as fout:
            for idx, line in enumerate(fin, 1):
                modified = False
                for sheet, mapping in vdm_map.items():
                    tag = f"[{sheet}]"
                    if tag in line:
                        m = re.search(rf"\[{sheet}\].*?Changing state from 0x([0-9a-fA-F]+) to 0x([0-9a-fA-F]+)", line)
                        if m:
                            from_hex, to_hex = m.group(1).lower(), m.group(2).lower()
                            from_dec = int(from_hex, 16)
                            to_dec = int(to_hex, 16)
                            from_str = mapping.get(from_dec, "")
                            to_str = mapping.get(to_dec, "")
                            new_line = re.sub(
                                rf"(from 0x{from_hex})(.*?to 0x{to_hex})",
                                rf"\1 ({from_str})\2 ({to_str})",
                                line
                            )
                            if not hex_found:
                                self.log_status("yes hexadecimal values for fota states found")
                                self.log_status("---converting to string---")
                                hex_found = True
                            self.log_status(f"Original line: {line.strip()}")
                            self.log_status(f"Modified line: {new_line.strip()}")
                            fout.write(new_line)
                            modified = True
                            break
                if not modified:
                    fout.write(line)
        self.log_status(f"Modified file saved to: {out_path}")
        self.generate_tables_from_vdm(out_path)

    def process_pcapng_file(self):
        self.processing = True
        self.process_button.configure(text="Processing")
        self.log_status("Processing .pcapng file...")
    
        def extract_and_process():
            try:
                tshark_path = r"C:\Program Files\Wireshark\tshark.exe"
                base_name = os.path.splitext(os.path.basename(self.selected_pcapng_file))[0]
                output_file = os.path.join(
                    os.path.dirname(self.selected_pcapng_file),
                    f"{base_name}_stream_vdm_log.txt"
                )
    
                # Use a single direct filter to extract UDP data without stream indexing
                self.log_status("Applying filter: ip.addr == 169.254.5.112 && udp")
                command_data = [
                    tshark_path,
                    "-r", self.selected_pcapng_file,
                    "-Y", "ip.addr == 169.254.5.112 && udp",  # Direct filter without stream index
                    "-Tfields", "-e", "data"
                ]
                result_data = subprocess.run(command_data, capture_output=True, text=True)
                udp_hex_lines = [line for line in result_data.stdout.strip().split('\n') if line.strip()]
                
                if not udp_hex_lines:
                    self.log_status("No UDP data found with the filter. Stopping further processing.")
                    messagebox.showerror("No UDP Data", "No UDP data found with the filter ip.addr == 169.254.5.112 && udp.")
                    self.process_button.configure(text="Process")
                    self.processing = False
                    return
                
                self.log_status(f"Found {len(udp_hex_lines)} UDP packets with data.")
                
                def hex_to_ascii(hex_str):
                    try:
                        bytes_object = bytes.fromhex(hex_str)
                        return bytes_object.decode("ascii", errors="replace")
                    except Exception:
                        return ""
    
                ascii_lines = [hex_to_ascii(line) for line in udp_hex_lines if line.strip()]
                with open(output_file, "w", encoding="utf-8") as out:
                    for line in ascii_lines:
                        if line.strip():
                            out.write(line + "\n")
                self.log_status(f"Extracted VDM log to: {output_file}")
    
                # Now check for hexadecimal values and convert to string
                self.selected_vdm_txt_file = output_file
                self.log_status("Processing extracted VDM log file...")
                self.process_vdm_txt_file()
            except Exception as e:
                self.log_status(f"Error processing .pcapng: {e}")
                messagebox.showerror("Error", f"Failed to process .pcapng: {e}", parent=self)
            finally:
                self.process_button.configure(text="Process")
                self.processing = False
    
        threading.Thread(target=extract_and_process).start()
    def find_excel_file(self):
        input_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "input")
        if not os.path.exists(input_dir):
            self.log_status(f"Error: Input directory not found at {input_dir}")
            return None
        for file in os.listdir(input_dir):
            if file.endswith("FcA_FOTA_State.xlsx"):
                return os.path.join(input_dir, file)
        self.log_status(f"Error: Excel file not found in {input_dir}")
        return None

    # --- Efficient Table Generation ---
    def generate_tables_from_vdm(self, vdm_file_path):
        self.log_status("Generating tables from modified VDM log...")
        with open(vdm_file_path, 'r', encoding='utf-8') as file:
            lines = file.readlines()
        filtered_events = self.get_filtered_events_from_lines(lines)
        if not filtered_events:
            self.log_status("No events found in VDM log after conversion.")
            messagebox.showinfo("No Events", "No events found in VDM log after conversion.")
            return
        df_filtered_events = pd.DataFrame(filtered_events, columns=["Event Name", "Line Number"])
        conditions_data = self.get_conditions_data_from_lines(lines, filtered_events)
        df_conditions = pd.DataFrame(conditions_data)
        self.display_tables_with_download(df_filtered_events, df_conditions, os.path.basename(vdm_file_path))
        self.log_status("Table generation complete.")

    def get_filtered_events_from_lines(self, lines):
        events_with_lines = []
        for line_number, line in enumerate(lines, start=1):
            if "vdm_smm_event.c." in line:
                name_match = re.search(r'name=([^,]+)', line)
                if name_match:
                    event_name = name_match.group(1).strip()
                    events_with_lines.append((event_name, line_number))
        return events_with_lines

    def get_conditions_data_from_lines(self, lines, filtered_events):
        conditions_data = []
        for event_name, line_number in filtered_events:
            status = self.check_event_conditions_from_lines(event_name, lines, line_number)
            variables = self.extract_variables_from_lines(event_name, lines, line_number)
            unmet_conditions = {k: v for k, v in status.items() if k != "Overall Status" and not v}
            conditions_data.append({
                "Event Name": event_name,
                "Line Number": line_number,
                "Status": status["Overall Status"],
                "Variables Data": variables,
                "Conditions": unmet_conditions
            })
        return conditions_data

    def check_event_conditions_from_lines(self, event_name, lines, event_line_number):
        try:
            start_line = max(0, event_line_number - 50)
            end_line = min(len(lines), event_line_number + 50)
            conditions = {
                "received_event": False,
                "event_name": False,
                "end_event": False,
                "finished_handling": False
            }
            for i in range(start_line, end_line):
                line = lines[i]
                if re.search(rf'received Event .*{re.escape(event_name)}', line):
                    conditions["received_event"] = True
                if re.search(rf'Event name=.*{re.escape(event_name)}', line):
                    conditions["event_name"] = True
                if re.search(rf'End event: .*{re.escape(event_name)}', line):
                    conditions["end_event"] = True
                if re.search(rf'--------- Finished handling .*{re.escape(event_name)}.*---------', line):
                    conditions["finished_handling"] = True
            overall_status = "Complete" if all(conditions.values()) else "Not Complete"
            return {
                "Event Name": event_name,
                "Received Event": conditions["received_event"],
                "Event Name Found": conditions["event_name"],
                "End Event": conditions["end_event"],
                "Finished Handling": conditions["finished_handling"],
                "Overall Status": overall_status
            }
        except Exception as e:
            return {
                "Event Name": event_name,
                "Received Event": False,
                "Event Name Found": False,
                "End Event": False,
                "Finished Handling": False,
                "Overall Status": f"Error: {e}"
            }

    def extract_variables_from_lines(self, event_name, lines, event_line_number):
        try:
            variables = []
            start_line = max(0, event_line_number - 10)
            end_line = min(len(lines), event_line_number + 50)
            inside_event_context = False
            for i in range(start_line, end_line):
                line = lines[i]
                if f"Event name={event_name}" in line:
                    inside_event_context = True
                elif "End event:" in line and event_name in line:
                    inside_event_context = False
                if inside_event_context and "[SMM] uint variable" in line:
                    variable_match = re.search(r'\[SMM\] (.*)', line)
                    if variable_match:
                        variables.append(variable_match.group(1))
            return variables if variables else None
        except Exception as e:
            return None

    def display_tables_with_download(self, df_filtered_events, df_conditions, filename_base):
        table_window = Toplevel(self)
        table_window.title(f"VDM Analysis - {filename_base}")
        table_window.geometry("1200x800")
        notebook = ttk.Notebook(table_window)
        notebook.pack(fill="both", expand=True)
        # Tab 1: Filtered Events
        events_frame = ttk.Frame(notebook)
        notebook.add(events_frame, text="Filtered Events")
        self.create_table_tab(events_frame, df_filtered_events, "events", filename_base)
        # Tab 2: Conditions Check
        conditions_frame = ttk.Frame(notebook)
        notebook.add(conditions_frame, text="Conditions Check")
        self.create_table_tab(conditions_frame, df_conditions, "conditions", filename_base)

    def create_table_tab(self, parent, df, table_type, filename_base):
        download_btn = ttk.Button(parent, text="Download as Excel",
                                command=lambda: self.download_table(df, f"{filename_base}_{table_type}.xlsx"))
        download_btn.pack(pady=5)
        search_frame = ttk.Frame(parent)
        search_frame.pack(fill="x", padx=5, pady=5)
        search_var = StringVar()
        search_entry = ttk.Entry(search_frame, textvariable=search_var)
        search_entry.pack(side="left", fill="x", expand=True, padx=2)
        tree = ttk.Treeview(parent, columns=list(df.columns), show="headings")
        for col in df.columns:
            tree.heading(col, text=col)
            tree.column(col, anchor="center", width=150, stretch=True)
            
        v_scroll = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        h_scroll = ttk.Scrollbar(parent, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
        tree.pack(side="left", fill="both", expand=True)
        v_scroll.pack(side="right", fill="y")
        h_scroll.pack(side="bottom", fill="x")
        for _, row in df.iterrows():
            tree.insert("", "end", values=row.tolist())
        status_bar = ttk.Label(parent, text=f"Total: {len(df)} items")
        status_bar.pack(side="bottom", pady=5)
        def filter_rows(*args):
            search = search_var.get().lower()
            tree.delete(*tree.get_children())
            for _, row in df.iterrows():
                if any(search in str(val).lower() for val in row):
                    tree.insert("", "end", values=row.tolist())
        search_var.trace_add("write", filter_rows)

        if table_type == "conditions" and "Status" in df.columns:
            filter_frame = ttk.Frame(parent)
            filter_frame.pack(fill="x", padx=5, pady=2)
            ttk.Label(filter_frame, text="Status:").pack(side="left", padx=2)
            status_var = StringVar(value="All")
            status_combo = ttk.Combobox(
                filter_frame, textvariable=status_var,
                values=["All", "Complete", "Not Complete"], state="readonly", width=15
            )
            status_combo.pack(side="left", padx=2)
            def filter_status(event=None):
                selected = status_var.get()
                tree.delete(*tree.get_children())
                for _, row in df.iterrows():
                    if selected == "All" or row["Status"] == selected:
                        tree.insert("", "end", values=row.tolist())
            status_combo.bind("<<ComboboxSelected>>", filter_status)

        # --- Double-click to open Notepad++ at line number ---
        def on_double_click(event):
            region = tree.identify("region", event.x, event.y)
            if region == "cell":
                selected_item = tree.identify_row(event.y)
                if selected_item:
                    item = tree.item(selected_item)
                    values = item["values"]
                    column = tree.identify_column(event.x)
                    # Check if the double-clicked column is "Line Number"
                    if column == "#2":  # "#2" is the second column (Line Number)
                        try:
                            line_num = int(values[1])
                            vdm_file = self.selected_vdm_txt_file.replace(".txt", "_converted.txt")
                            notepad_paths = [
                                r"C:\Program Files\Notepad++\notepad++.exe",
                                r"C:\Program Files (x86)\Notepad++\notepad++.exe"
                            ]
                            for exe in notepad_paths:
                                if os.path.exists(exe):
                                    subprocess.Popen([exe, f"-n{line_num}", vdm_file])
                                    return
                            # If not found, fallback to PATH
                            try:
                                subprocess.Popen(["notepad++", f"-n{line_num}", vdm_file])
                            except Exception:
                                self.log_status("Notepad++ not found. Please install Notepad++ or add it to your PATH.")
                                messagebox.showerror("Notepad++ Not Found", "Notepad++ not found. Please install Notepad++ or add it to your PATH.")
                        except Exception as e:
                            self.log_status(f"Failed to open Notepad++: {e}")
        tree.bind("<Double-1>", on_double_click)

    def download_table(self, df, default_filename):
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=default_filename,
            filetypes=[("Excel files", "*.xlsx")]
        )
        if file_path:
            try:
                df.to_excel(file_path, index=False)
                self.log_status(f"Table exported to {file_path}")
                messagebox.showinfo("Export", f"Table exported to {file_path}")
            except Exception as e:
                self.log_status(f"Export failed: {e}")
                messagebox.showerror("Export Error", str(e))
    def clear_files(self):
        """Clear selected files, reset the interface, and clear terminal output."""
        self.selected_pcapng_file = None
        self.selected_vdm_txt_file = None
        if hasattr(self, 'file_list'):
            self.file_list.delete(0, tk.END)
        self.reset_progress()
        if hasattr(self, 'status_terminal'):
            self.status_terminal.config(state='normal')
            self.status_terminal.delete(1.0, tk.END)
            self.status_terminal.insert(1.0, "Terminal output cleared.\n")
            self.status_terminal.config(state='disabled')
            self.status_terminal.see(1.0)
        self.log_status("Cleared all selected files and terminal output.")

    def reset_progress(self):
        """Reset the progress bar and status label to initial state."""
        if hasattr(self, 'progress_bar'):
            self.progress_bar['value'] = 0
            self.progress_bar.configure(style='Red.Horizontal.TProgressbar')
        if hasattr(self, 'status_label'):
            self.status_label.config(text="Status: Ready")
        self.update_idletasks()  # Force update the GUI

    def get_vdm_state_mapping(self, excel_file):
        import openpyxl
        wb = openpyxl.load_workbook(excel_file, data_only=True)
        mapping = {}

        # DST: rows 2-76, columns A (state), B (dec)
        if "DST" in wb.sheetnames:
            sheet = wb["DST"]
            dst_map = {}
            for row in range(2, 77):
                state = sheet.cell(row=row, column=1).value
                dec = sheet.cell(row=row, column=2).value
                if dec is not None and state is not None:
                    cleaned_state = re.sub(r'\s*///<.*', '', str(state))
                    cleaned_state = cleaned_state.split(',')[0]
                    cleaned_state = ''.join(c for c in cleaned_state if c.isprintable()).strip()
                    if int(dec) not in dst_map:
                        dst_map[int(dec)] = cleaned_state
            mapping["DST"] = dst_map

        # OCA: rows 2-25
        if "OCA" in wb.sheetnames:
            sheet = wb["OCA"]
            oca_map = {}
            for row in range(2, 26):
                state = sheet.cell(row=row, column=1).value
                dec = sheet.cell(row=row, column=2).value
                if dec is not None and state is not None:
                    cleaned_state = re.sub(r'\s*///<.*', '', str(state))
                    cleaned_state = cleaned_state.split(',')[0]
                    cleaned_state = ''.join(c for c in cleaned_state if c.isprintable()).strip()
                    if int(dec) not in oca_map:
                        oca_map[int(dec)] = cleaned_state
            mapping["OCA"] = oca_map

        # VUM: rows 2-70
        if "VUM" in wb.sheetnames:
            sheet = wb["VUM"]
            vum_map = {}
            for row in range(2, 71):
                state = sheet.cell(row=row, column=1).value
                dec = sheet.cell(row=row, column=2).value
                if dec is not None and state is not None:
                    cleaned_state = re.sub(r'\s*///<.*', '', str(state))
                    cleaned_state = cleaned_state.split(',')[0]
                    cleaned_state = ''.join(c for c in cleaned_state if c.isprintable()).strip()
                    if int(dec) not in vum_map:
                        vum_map[int(dec)] = cleaned_state
            mapping["VUM"] = vum_map

        # FUIETH: rows 2-42
        if "FUIETH" in wb.sheetnames:
            sheet = wb["FUIETH"]
            fuieth_map = {}
            for row in range(2, 43):
                state = sheet.cell(row=row, column=1).value
                dec = sheet.cell(row=row, column=2).value
                if dec is not None and state is not None:
                    cleaned_state = re.sub(r'\s*///<.*', '', str(state))
                    cleaned_state = cleaned_state.split(',')[0]
                    cleaned_state = ''.join(c for c in cleaned_state if c.isprintable()).strip()
                    if int(dec) not in fuieth_map:
                        fuieth_map[int(dec)] = cleaned_state
            mapping["FUIETH"] = fuieth_map

        # OCASTUB: rows 3-25
        if "OCASTUB" in wb.sheetnames:
            sheet = wb["OCASTUB"]
            ocastub_map = {}
            for row in range(3, 26):
                state = sheet.cell(row=row, column=1).value
                dec = sheet.cell(row=row, column=2).value
                if dec is not None and state is not None:
                    cleaned_state = re.sub(r'\s*///<.*', '', str(state))
                    cleaned_state = cleaned_state.split(',')[0]
                    cleaned_state = ''.join(c for c in cleaned_state if c.isprintable()).strip()
                    if int(dec) not in ocastub_map:
                        ocastub_map[int(dec)] = cleaned_state
            mapping["OCASTUB"] = ocastub_map

        # FUI_DUAL: rows 3-45
        if "FUI_DUAL" in wb.sheetnames:
            sheet = wb["FUI_DUAL"]
            fui_dual_map = {}
            for row in range(3, 46):
                state = sheet.cell(row=row, column=1).value
                dec = sheet.cell(row=row, column=2).value
                if dec is not None and state is not None:
                    cleaned_state = re.sub(r'\s*///<.*', '', str(state))
                    cleaned_state = cleaned_state.split(',')[0]
                    cleaned_state = ''.join(c for c in cleaned_state if c.isprintable()).strip()
                    if int(dec) not in fui_dual_map:
                        fui_dual_map[int(dec)] = cleaned_state
            mapping["FUI_DUAL"] = fui_dual_map

        return mapping

if __name__ == "__main__":
    app = MainApplication()
    app.mainloop()