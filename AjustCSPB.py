# -- coding: utf-8 --
"""
Created on Fri Jan 10 11:22:50 2025

@author: Flor
"""

from openpyxl.styles import PatternFill, Font
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import numpy as np
from pathlib import Path
import os

class sf_roundoff:
    def adjust_to_sig_figs(inc, number, sig_figs, flag, r_int, r_mag):
        if isinstance(number, str):
            return number
        if pd.isna(number):
            return ""
        if number == 0 or sig_figs <= 0:
            return "0"
        try:
            num = float(number)
            abs_num = abs(num)
            mag = int(np.floor(np.log10(abs_num)))+1
            if r_mag>=mag:
                return "ND"
            if flag=="dec" :
                return "{:.{}f}".format(num, r_int)
            elif abs_num < 10 and flag== "ent":
                return "{:.0f}".format(num)
            elif abs_num >= 10  and flag== "ent":
                scaled = num / (10**(r_int+1))
                rounded = round(scaled, 1) * (10**(r_int+1))
                return "{:.0f}".format(rounded)
        except:
            return str(number)
        
    def adjust_inc_to_sig_figs(number):
        if isinstance(number, str):
            return number, 0, 0, "err", 0
        if pd.isna(number):
            return "",0, 0, "err", 0
        if number == 0:
            return "0", 0, 0, "err", 0
        try:
            num = float(number)
            ul = abs(num / 2)
            r_mag = int(np.floor(np.log10(ul)))
            r_int = abs(r_mag)
            if num < 2:
                rounded = "{:.{}f}".format(num, r_int)
                if '.' in rounded:
                    int_part, dec_part = rounded.split('.', 1)
                    return rounded, r_int, r_mag, "dec", len(dec_part)
                else:
                    return rounded, r_int, r_mag, "ent", len(rounded)               
            else:
                scaled = num / (10**(r_int+1))
                rounds = round(scaled, 1) * (10**(r_int+1))
                rounded = "{:.0f}".format(rounds)
                return rounded, r_int, r_mag, "ent", len(rounded)      
        except:
            return str(number), 0, 0, "err", 0

class SignificantFigures:
    def __init__(self, df):
        # Make a copy and clean the data
        self.df = df.copy()
        # Clean index (nucleide names)
        self.df.index = self.df.index.map(str.strip)
        # Clean column names (sample names)
        self.df.columns = self.df.columns.set_levels([level.astype(str).str.strip() for level in self.df.columns.levels])

    def adjust_dic(self, df):
        self.df = df
        adjusted_df_float = self.df.copy()
        adjusted_df = adjusted_df_float.astype('string')
        for sample in self.df.columns.levels[0]:
            sample = str(sample).strip()  # Clean sample name
            for idx in self.df.index:
                idx = str(idx).strip()  # Clean nucleide name
                fm_val = self.df.at[idx, (sample, 'FM Corr')]
                inc_val = self.df.at[idx, (sample, 'Inc Corr')]
                ld_val = self.df.at[idx, (sample, 'LD Corr')]
                if (isinstance(fm_val, str) and fm_val == "ND" and 
                    isinstance(inc_val, str) and inc_val == "ND"):
                    if not isinstance(ld_val, str) and not pd.isna(ld_val):
                        adjusted_ld, ld_int, ld_mag, flag, ld_sig_figs  = sf_roundoff.adjust_inc_to_sig_figs(ld_val)
                        adjusted_df.at[idx, (sample, 'LD Corr')] = str(adjusted_ld)
                    adjusted_df.at[idx, (sample, 'FM Corr')] = "ND"
                    adjusted_df.at[idx, (sample, 'Inc Corr')] = "ND"
                elif pd.isna(fm_val) or pd.isna(inc_val):
                    adjusted_df.at[idx, (sample, 'FM Corr')] = ""
                    adjusted_df.at[idx, (sample, 'Inc Corr')] = ""
                    adjusted_df.at[idx, (sample, 'LD Corr')] = ""
                else:
                    if not isinstance(inc_val, str) and not pd.isna(inc_val):
                        adjusted_inc, r_int, r_mag, flag, inc_sig_figs = sf_roundoff.adjust_inc_to_sig_figs(inc_val)
                        adjusted_df.at[idx, (sample, 'Inc Corr')] = str(adjusted_inc)
                        if not isinstance(fm_val, str) and not pd.isna(fm_val):
                            adjusted_fm = sf_roundoff.adjust_to_sig_figs(adjusted_inc, fm_val, inc_sig_figs, flag, r_int, r_mag)
                            adjusted_df.at[idx, (sample, 'FM Corr')] = str(adjusted_fm)
                        if not isinstance(ld_val, str) and not pd.isna(ld_val):
                            adjusted_ld = sf_roundoff.adjust_to_sig_figs(adjusted_inc, ld_val, inc_sig_figs, flag, r_int, r_mag)
                            adjusted_df.at[idx, (sample, 'LD Corr')] = str(adjusted_ld)
        return adjusted_df
        
    def adjust_results(self, df, range_list, sig_output_path):
        adjusted_df = self.adjust_dic(df)
        adjusted_df = adjusted_df.astype(str)
        try:
            with pd.ExcelWriter(sig_output_path, engine='openpyxl') as writer:
                # Write original data
                df.to_excel(writer, sheet_name='Sin ajustar')
                # Process and write adjusted data with styling
                adjusted_df.to_excel(writer, sheet_name='Ajustados')
                aju_worksheet = writer.sheets['Ajustados']
                # Apply styles for out-of-range values
                red_font = Font(bold=True, color='FFFF0000')
                # Apply styling for out-of-range values
                for oor_item in range_list:
                    element = str(oor_item['elemento']).strip()
                    sample = str(oor_item['muestra_n']).strip()
                    for row_idx in range(1, aju_worksheet.max_row + 1):
                        cell_value = str(aju_worksheet.cell(row=row_idx, column=1).value).strip()
                        if cell_value == element:
                            for col_idx in range(2, aju_worksheet.max_column + 1):
                                header_cell = aju_worksheet.cell(row=1, column=col_idx)
                                header_value = str(header_cell.value).strip()
                                if header_value == sample:
                                    cell = aju_worksheet.cell(row=row_idx, column=col_idx)
                                    cell.font = red_font
            return True
        except:
            return False


class RangeChecker:
    def __init__(self):
        self.ranges = {}
        
    def load_ranges(self, filename):
        try:
            df = pd.read_excel(filename)
            for _, row in df.iterrows():
                # Strip whitespace from element name
                element = str(row['Elemento']).strip()
                min_val = row['Min μg/g']
                max_val = row['Max μg/g']
                self.ranges[element] = {'min': min_val, 'max': max_val}
            return True
        except Exception as e:
            print(f"Error loading ranges: {str(e)}")
            return False

    def create_range_report(self, input_file, output_file):
        try:
            # Read the input file with multi-index columns
            df = pd.read_excel(input_file, header=[0, 1], index_col=0)
            # Clean index (nucleide names) by stripping whitespace
            df.index = df.index.map(str.strip)
            # Clean column names (sample names) by stripping whitespace
            df.columns = df.columns.set_levels([level.astype(str).str.strip() for level in df.columns.levels])
            # Create the output DataFrame with the correct column structure
            output_df = pd.DataFrame(columns=['Elemento', 'Min μg/g', 'Max μg/g'])
            # Fill in the range data
            elements = list(self.ranges.keys())
            output_df['Elemento'] = elements
            output_df['Min μg/g'] = [self.ranges[elem]['min'] for elem in elements]
            output_df['Max μg/g'] = [self.ranges[elem]['max'] for elem in elements]
            # Get all unique sample names
            samples = df.columns.get_level_values(0).unique()
            # Add sample columns and fill with FM Corr values
            for sample in samples:
                sample = str(sample).strip()
                col_name = f"{sample}"
                output_df[col_name] = ""  # Initialize empty column
                for idx, element in enumerate(elements):
                    element = str(element).strip()
                    try:
                        fm_value = df.loc[element, (sample, 'FM Corr')]
                        if not (isinstance(fm_value, str) and fm_value == "ND"):
                            output_df.at[idx, col_name] = fm_value
                        else:
                            output_df.at[idx, col_name] = -1
                    except:
                        continue
            # Save to Excel
            writer = pd.ExcelWriter(output_file, engine='openpyxl')
            output_df.to_excel(writer, sheet_name='Hoja1', index=False)
            # Get the worksheet
            worksheet = writer.sheets['Hoja1']
            # Apply conditional formatting
            red_fill = PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')
            pink_fill = PatternFill(start_color='FFFFC0CB', end_color='FFFFC0CB', fill_type='solid')
            # Find the starting column for sample data
            sample_start_col = 4  # A=1, B=2, C=3, D=4
            # Check each cell against its range
            oor_list = []
            for row, element in enumerate(elements, start=2):
                element = str(element).strip()
                min_val = self.ranges[element]['min']
                max_val = self.ranges[element]['max']
                for col in range(sample_start_col, worksheet.max_column + 1):
                    cell = worksheet.cell(row=row, column=col)
                    elemen = worksheet.cell(row=row, column=1)
                    sample_cell = worksheet.cell(row=1, column=col)
                    try:
                        value = float(cell.value)
                        ele_str = str(elemen.value).strip()
                        sample_n = str(sample_cell.value).strip()
                        if value < min_val or value > max_val:
                            cell.fill = red_fill
                            elemen.fill = pink_fill
                            oor_list.append({'elemento': ele_str,'muestra_n': sample_n, 'valor_fm': value})
                    except (ValueError, TypeError):
                        continue
            writer.close()
            return True, oor_list
        except Exception as e:
            print(f"Error in create_range_report: {str(e)}")
            return False, []

class ExcelProcessor:
    def __init__(self):
        self.root = tk.Tk()
        self.selected_file = tk.StringVar()
        self.range_file = tk.StringVar(value="C:\\Yaguarete\\Ajuste\\ChequeoRango.xlsx")
        self.check_ranges = tk.BooleanVar(value=False)  # Checkbox variable
        self.elements_text = tk.StringVar()  # Variable for elements list
        icon_path = "C:\\Yaguarete\\Ajuste\\decimal.ico"
        try:
            self.root.iconbitmap(icon_path)
        except:
            print("No se pudo cargar imagen")
        self.root.title("AjusteCs")
        self.root.geometry("400x260")  # Height adjusted for elements list
        self.center_window()
        self.range_checker = RangeChecker()
        # Try to load the default range file
        try:
            self.range_checker.load_ranges(self.range_file.get())
            self.update_elements_list()
        except:
            messagebox.showwarning("Advertencia", "No se pudo cargar el archivo de rangos predeterminado.\n" "Por favor, seleccione el archivo manualmente.")      
        self.create_widgets()
    
    def center_window(self):
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        window_width = 500
        window_height = 250  # Increased height for elements list
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")
        
    def create_widgets(self):
        # Main container frame with padding
        main_frame = tk.Frame(self.root, padx = 10, pady = 10)
        main_frame.grid(row=0, column=0, sticky='nsew')
        # Container for the two main frames
        content_frame = tk.Frame(main_frame, pady = 5)
        content_frame.grid(row=0, column=0, padx = (0,10), sticky='nsew')
        # Left frame - File Selection
        self.create_file_selection_frame(content_frame)
        # Right frame - Range Control
        self.create_range_control_frame(content_frame)
        # Bottom process button
        process_button = tk.Button(main_frame, text="Procesar Archivo", command=self.process_file,font=("Arial", 11, "bold"))
        process_button.grid(row=6, column=0, sticky='ns')

    def create_file_selection_frame(self, parent):
        file_frame = tk.LabelFrame(parent, text="Selección de archivo de resultados: ", font=("Arial", 12, "bold"))
        file_frame.grid(row=0, column=0, sticky='ew')
        select_label = tk.Label(file_frame,  text="Archivo de resultados a procesar:", justify="left", font=("Arial", 11))
        select_label.grid(row=1, column=0, padx = 10, pady = (5, 0), sticky='ew')
        file_entry = tk.Entry(file_frame, textvariable=self.selected_file, width=55)
        file_entry.grid(row=2, column=0, padx = (10,0), sticky='ew', pady = (0,10))
        select_archivo = tk.Button(file_frame, text="Seleccionar Excel", command=self.select_file, font=("Arial", 10))
        select_archivo.grid(row=2, column=1, pady = (0,10), padx = (5,10), sticky='ew')

    def create_range_control_frame(self, parent):
        self.range_frame = tk.LabelFrame(parent)
        self.range_frame.grid(row=3, column=0, sticky='nsew', pady = (10, 0))
        self.range_container = tk.Frame(self.range_frame)
        self.range_container.grid(row=3, column=0, sticky='nsew')
        # Checkbox with padding
        range_check = tk.Checkbutton(self.range_frame, text="Realizar chequeo de rangos de trabajo:", font=("Arial", 11), variable=self.check_ranges, command=self.toggle_range_check)
        range_check.grid(row=0, column=0,  sticky='nsw', padx = 10, pady = (2, 2))
        # Create the widgets that will be toggled
        self.create_range_widgets()

    def create_range_widgets(self):
        # These widgets will be hidden/shown based on checkbox
        self.range_entry = tk.Entry(self.range_container, textvariable=self.range_file, width=50)
        self.range_entry.grid(row=4, column=0, padx = (10,0), sticky='ew')
        self.range_button = tk.Button(self.range_container, text="Archivo de rangos",command=self.change_range_file, font=("Arial", 10))
        self.range_button.grid(row=4, column=1, padx = (5,10), sticky='ew')
        self.elements_label = tk.Label(self.range_container,  textvariable=self.elements_text, wraplength=550, font=("Arial", 9, "italic"))
        self.elements_label.grid(row=5, column=0, padx = (10,0), sticky='w')
        # Initially hide the widgets except the checkbox
        self.hide_range_widgets()

    def hide_range_widgets(self):
        for widget in [self.range_entry, self.range_button, self.elements_label]:
            widget.grid_remove()

    def show_range_widgets(self):
        self.range_entry.grid(row=4, column=0)
        self.range_button.grid(row=4, column=1)
        self.elements_label.grid(row=5, column=0)

    def toggle_range_check(self):
        if self.check_ranges.get():
            self.show_range_widgets()
            self.update_elements_list()
        else:
            self.hide_range_widgets()

    def update_elements_list(self):
        if hasattr(self.range_checker, 'ranges'):
            elements = sorted(self.range_checker.ranges.keys())
            if elements:
                elements_str = "Elementos del archivo: " + ", ".join(elements)
                self.elements_text.set(elements_str)
            else:
                self.elements_text.set("")
        else:
            self.elements_text.set("")

    def select_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")],title="Seleccionar archivo para procesar")
        if file_path:
            self.selected_file.set(file_path)
            
    def change_range_file(self):
        file_path = filedialog.askopenfilename( filetypes=[("Excel files", "*.xlsx")],title="Seleccionar archivo de rangos",initialdir= "C:\\Yaguarete\\Ajuste")
        if file_path:
            self.range_file.set(file_path)
            if self.range_checker.load_ranges(file_path):
                self.update_elements_list()
                messagebox.showinfo("Éxito", "Archivo de rangos cargado exitosamente!")
            else:
                messagebox.showerror("Error", "Error al cargar el archivo de rangos")  

    def process_file(self):
        if not self.selected_file.get():
            messagebox.showwarning("Advertencia", "Por favor seleccione un archivo para procesar")
            return
        try:
            input_path = self.selected_file.get()
            # Read the Excel file
            df = pd.read_excel(input_path, header=[0, 1], index_col=0)
            # Clean index (nucleide names) by stripping whitespace
            df.index = df.index.map(str.strip)
            # Clean column names (sample names) by stripping whitespace
            df.columns = df.columns.set_levels([level.astype(str).str.strip() for level in df.columns.levels])
            # Initialize empty out-of-range list
            oor_list = []
            # Process range check only if checkbox is checked
            if self.check_ranges.get():
                range_output_path = Path(input_path)
                range_filename = f"{range_output_path.stem} rangos{range_output_path.suffix}"
                range_output_path = range_output_path.parent / range_filename
                success, oor_list = self.range_checker.create_range_report(input_path, range_output_path)
                if not success:
                    messagebox.showerror("Error", "Ocurrió un error en el chequeo de rangos")
                    return
            # Process significant figures
            sig_output_path = Path(input_path)
            sig_filename = f"{sig_output_path.stem} con ajuste{sig_output_path.suffix}"
            sig_output_path = sig_output_path.parent / sig_filename
            sf = SignificantFigures(df)
            success2 = sf.adjust_results(df, oor_list, sig_output_path)
            if not success2:
                messagebox.showerror("Error", "Ocurrió un error en el ajuste")
                return
            # Open files based on checkbox state
            if self.check_ranges.get():
                os.startfile(range_output_path)
            os.startfile(sig_output_path)
            messagebox.showinfo("Éxito :)", "Archivo procesado!")
        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error al procesar los archivos: {str(e)}")
    
    def run(self):
        self.root.mainloop()

if __name__ == "__main__":
    app = ExcelProcessor()
    app.run()