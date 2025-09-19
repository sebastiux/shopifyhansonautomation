import pandas as pd
import numpy as np
import os
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

class ShopifyInventoryImporter:
    def __init__(self, root):
        self.root = root
        self.root.title("Importador de Inventario Shopify - VERSIÓN FINAL CORREGIDA")
        self.root.geometry("1000x700")
        
        self.input_file = None
        self.output_dir = None
        self.location = "Pieles Hanson"
        self.products_df = None
        
        self.create_widgets()
    
    def create_widgets(self):
        # Frame principal
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill='both', expand=True)
        
        # Título
        ttk.Label(main_frame, text="IMPORTADOR DE INVENTARIO SHOPIFY - SIN CONFLICTOS", 
                 font=('Arial', 16, 'bold')).pack(pady=10)
        
        # Descripción
        description = """
        ✅ VERSIÓN CORREGIDA - Elimina conflictos de "On hand (current)"
        
        Este programa genera el CSV de inventario evitando el error de desajuste.
        Opciones: Sin columna "On hand (current)" o con valor 0.
        """
        ttk.Label(main_frame, text=description, font=('Arial', 10)).pack(pady=5)
        
        # Frame de archivo de entrada
        input_frame = ttk.LabelFrame(main_frame, text="1. CSV de Productos", padding="10")
        input_frame.pack(fill='x', pady=10)
        
        self.input_label = ttk.Label(input_frame, text="No se ha seleccionado archivo", 
                                    relief=tk.SUNKEN, width=60)
        self.input_label.pack(side='left', padx=5)
        
        ttk.Button(input_frame, text="📁 Seleccionar CSV", 
                  command=self.load_csv).pack(side='left', padx=5)
        
        ttk.Button(input_frame, text="👁️ Vista Previa", 
                  command=self.preview_data).pack(side='left', padx=5)
        
        # Frame de salida
        output_frame = ttk.LabelFrame(main_frame, text="2. Carpeta de Salida", padding="10")
        output_frame.pack(fill='x', pady=10)
        
        self.output_label = ttk.Label(output_frame, text="No se ha seleccionado carpeta", 
                                     relief=tk.SUNKEN, width=60)
        self.output_label.pack(side='left', padx=5)
        
        ttk.Button(output_frame, text="📂 Seleccionar Carpeta", 
                  command=self.select_output_dir).pack(side='left', padx=5)
        
        # Configuración
        config_frame = ttk.LabelFrame(main_frame, text="3. Configuración IMPORTANTE", padding="10")
        config_frame.pack(fill='x', pady=10)
        
        # Nombre de ubicación
        location_frame = ttk.Frame(config_frame)
        location_frame.pack(fill='x', pady=5)
        
        ttk.Label(location_frame, text="📍 Ubicación en Shopify:").pack(side='left')
        self.location_entry = ttk.Entry(location_frame, width=30)
        self.location_entry.insert(0, "Pieles Hanson")
        self.location_entry.pack(side='left', padx=10)
        
        # OPCIÓN CRÍTICA: Manejo de On hand (current)
        ttk.Label(config_frame, text="⚠️ CONFIGURACIÓN CRÍTICA - On hand (current):", 
                 font=('Arial', 11, 'bold'), foreground='red').pack(anchor='w', pady=10)
        
        self.current_handling = tk.StringVar(value="remove")
        
        ttk.Radiobutton(config_frame, 
                       text="🎯 ELIMINAR columna 'On hand (current)' (RECOMENDADO)",
                       variable=self.current_handling, 
                       value="remove").pack(anchor='w', padx=20)
        
        ttk.Radiobutton(config_frame, 
                       text="Poner 'On hand (current)' = 0 (inventario actual en Shopify es 0)",
                       variable=self.current_handling, 
                       value="zero").pack(anchor='w', padx=20)
        
        ttk.Radiobutton(config_frame, 
                       text="Usar valores del CSV (solo si coinciden con Shopify)",
                       variable=self.current_handling, 
                       value="keep").pack(anchor='w', padx=20)
        
        # Otras opciones
        ttk.Label(config_frame, text="Otras opciones:", 
                 font=('Arial', 10, 'bold')).pack(anchor='w', pady=(10, 5))
        
        self.include_zero = tk.BooleanVar(value=True)
        ttk.Checkbutton(config_frame, text="Incluir productos con inventario 0", 
                       variable=self.include_zero).pack(anchor='w', padx=20)
        
        self.fix_skus = tk.BooleanVar(value=True)
        ttk.Checkbutton(config_frame, text="Corregir SKUs numéricos (quitar .0)", 
                       variable=self.fix_skus).pack(anchor='w', padx=20)
        
        # Botones de acción
        action_frame = ttk.Frame(main_frame)
        action_frame.pack(pady=15)
        
        self.generate_btn = ttk.Button(action_frame, 
                                      text="🚀 GENERAR CSV SIN CONFLICTOS", 
                                      command=self.generate_inventory_csv,
                                      style='Accent.TButton')
        self.generate_btn.pack(side='left', padx=5)
        
        ttk.Button(action_frame, text="🔧 Generar Versión Simple", 
                  command=self.generate_simple_csv).pack(side='left', padx=5)
        
        ttk.Button(action_frame, text="📊 Ver Resumen", 
                  command=self.show_summary).pack(side='left', padx=5)
        
        # Progress bar
        self.progress = ttk.Progressbar(main_frame, mode='determinate')
        self.progress.pack(fill='x', pady=5)
        
        # Status
        self.status_label = ttk.Label(main_frame, text="Listo para procesar", font=('Arial', 9))
        self.status_label.pack()
        
        # Log
        log_frame = ttk.LabelFrame(main_frame, text="Log de Proceso", padding="5")
        log_frame.pack(fill='both', expand=True)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=12)
        self.log_text.pack(fill='both', expand=True)
    
    def log(self, message, level="INFO"):
        """Agregar mensaje al log"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        prefix = "✓" if level == "SUCCESS" else "⚠" if level == "WARNING" else "❌" if level == "ERROR" else "•"
        self.log_text.insert(tk.END, f"[{timestamp}] {prefix} {message}\n")
        self.log_text.see(tk.END)
        self.root.update()
    
    def update_status(self, message):
        """Actualizar status"""
        self.status_label.config(text=message)
        self.root.update()
    
    def load_csv(self):
        """Cargar CSV de productos"""
        filename = filedialog.askopenfilename(
            title="Seleccionar CSV de productos",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        
        if filename:
            try:
                self.input_file = filename
                self.input_label.config(text=os.path.basename(filename))
                
                self.products_df = pd.read_csv(filename, encoding='utf-8-sig')
                
                self.log(f"✓ Archivo cargado: {os.path.basename(filename)}", "SUCCESS")
                self.log(f"  • Total de filas: {len(self.products_df)}")
                
                # Analizar inventario
                if 'Variant Inventory Qty' in self.products_df.columns:
                    total_inventory = self.products_df['Variant Inventory Qty'].sum()
                    with_stock = (self.products_df['Variant Inventory Qty'] > 0).sum()
                    self.log(f"  • Inventario total: {int(total_inventory)} unidades")
                    self.log(f"  • Variantes con stock: {with_stock}")
                
            except Exception as e:
                messagebox.showerror("Error", f"Error al cargar archivo: {str(e)}")
                self.log(f"Error: {str(e)}", "ERROR")
    
    def select_output_dir(self):
        """Seleccionar directorio de salida"""
        directory = filedialog.askdirectory(title="Seleccionar carpeta de salida")
        if directory:
            self.output_dir = directory
            self.output_label.config(text=directory)
            self.log(f"✓ Carpeta de salida: {directory}", "SUCCESS")
    
    def generate_inventory_csv(self):
        """Generar CSV de inventario sin conflictos"""
        if not self.input_file or not self.output_dir:
            messagebox.showwarning("Advertencia", "Selecciona archivo CSV y carpeta de salida")
            return
        
        try:
            self.generate_btn.config(state='disabled')
            self.progress['value'] = 0
            
            self.log("\n" + "="*60)
            self.log("GENERANDO CSV DE INVENTARIO SIN CONFLICTOS")
            self.log("="*60)
            
            location_name = self.location_entry.get().strip()
            handling_method = self.current_handling.get()
            
            self.log(f"📍 Ubicación: {location_name}")
            
            if handling_method == "remove":
                self.log("🎯 Método: ELIMINAR columna 'On hand (current)'", "SUCCESS")
            elif handling_method == "zero":
                self.log("🎯 Método: 'On hand (current)' = 0", "SUCCESS")
            else:
                self.log("🎯 Método: Mantener valores originales", "WARNING")
            
            # Leer CSV
            df = pd.read_csv(self.input_file, encoding='utf-8-sig')
            total_rows = len(df)
            
            # Corregir SKUs
            if self.fix_skus.get() and 'Variant SKU' in df.columns:
                self.log("Corrigiendo SKUs numéricos...")
                df['Variant SKU'] = df['Variant SKU'].apply(
                    lambda x: str(int(float(x))) if pd.notna(x) and x != '' else ''
                )
            
            # Crear lista para inventario
            inventory_rows = []
            processed = 0
            
            for idx, row in df.iterrows():
                self.progress['value'] = (idx / total_rows) * 100
                self.update_status(f"Procesando {idx + 1}/{total_rows}")
                
                # SKU
                sku = str(row.get('Variant SKU', '')).strip()
                if not sku or sku == 'nan':
                    continue
                
                # Inventario a establecer
                new_inventory = 0
                if 'Variant Inventory Qty' in row and pd.notna(row['Variant Inventory Qty']):
                    try:
                        new_inventory = int(float(row['Variant Inventory Qty']))
                    except:
                        new_inventory = 0
                
                # Skip si no tiene inventario y no incluimos ceros
                if new_inventory == 0 and not self.include_zero.get():
                    continue
                
                # Crear fila según el método elegido
                if handling_method == "remove":
                    # SIN columna "On hand (current)"
                    inventory_row = {
                        'Handle': str(row.get('Handle', '')),
                        'Title': str(row.get('Title', '')) if pd.notna(row.get('Title')) else '',
                        'Option1 Name': str(row.get('Option1 Name', '')) if pd.notna(row.get('Option1 Name')) else '',
                        'Option1 Value': str(row.get('Option1 Value', '')) if pd.notna(row.get('Option1 Value')) else '',
                        'Option2 Name': str(row.get('Option2 Name', '')) if pd.notna(row.get('Option2 Name')) else '',
                        'Option2 Value': str(row.get('Option2 Value', '')) if pd.notna(row.get('Option2 Value')) else '',
                        'Option3 Name': '',
                        'Option3 Value': '',
                        'SKU': sku,
                        'HS Code': '',
                        'COO': '',
                        'Location': location_name,
                        'Bin name': '',
                        'Incoming (not editable)': 0,
                        'Unavailable (not editable)': 0,
                        'Committed (not editable)': 0,
                        'Available (not editable)': new_inventory,
                        # NO incluimos 'On hand (current)'
                        'On hand (new)': new_inventory
                    }
                else:
                    # CON columna "On hand (current)"
                    current_value = 0 if handling_method == "zero" else new_inventory
                    
                    inventory_row = {
                        'Handle': str(row.get('Handle', '')),
                        'Title': str(row.get('Title', '')) if pd.notna(row.get('Title')) else '',
                        'Option1 Name': str(row.get('Option1 Name', '')) if pd.notna(row.get('Option1 Name')) else '',
                        'Option1 Value': str(row.get('Option1 Value', '')) if pd.notna(row.get('Option1 Value')) else '',
                        'Option2 Name': str(row.get('Option2 Name', '')) if pd.notna(row.get('Option2 Name')) else '',
                        'Option2 Value': str(row.get('Option2 Value', '')) if pd.notna(row.get('Option2 Value')) else '',
                        'Option3 Name': '',
                        'Option3 Value': '',
                        'SKU': sku,
                        'HS Code': '',
                        'COO': '',
                        'Location': location_name,
                        'Bin name': '',
                        'Incoming (not editable)': 0,
                        'Unavailable (not editable)': 0,
                        'Committed (not editable)': 0,
                        'Available (not editable)': new_inventory,
                        'On hand (current)': current_value,  # 0 o valor actual
                        'On hand (new)': new_inventory
                    }
                
                inventory_rows.append(inventory_row)
                processed += 1
            
            # Crear DataFrame
            inventory_df = pd.DataFrame(inventory_rows)
            
            # Guardar CSV
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            
            if handling_method == "remove":
                output_filename = f"inventory_NO_CONFLICT_{timestamp}.csv"
            else:
                output_filename = f"inventory_{handling_method}_{timestamp}.csv"
            
            output_path = os.path.join(self.output_dir, output_filename)
            
            inventory_df.to_csv(output_path, index=False, encoding='utf-8-sig')
            
            self.progress['value'] = 100
            
            # Log final
            self.log("="*60)
            self.log(f"✅ CSV GENERADO SIN CONFLICTOS", "SUCCESS")
            self.log(f"📁 Archivo: {output_filename}", "SUCCESS")
            self.log(f"📦 Variantes procesadas: {processed}", "SUCCESS")
            self.log(f"📊 Inventario total: {inventory_df['On hand (new)'].sum()} unidades", "SUCCESS")
            
            if handling_method == "remove":
                self.log("✅ Columna 'On hand (current)' ELIMINADA - No habrá conflictos", "SUCCESS")
            elif handling_method == "zero":
                self.log("✅ 'On hand (current)' = 0 - Compatible con inventario vacío", "SUCCESS")
            
            self.log("="*60)
            
            # Instrucciones finales
            instructions = """
            
INSTRUCCIONES PARA IMPORTAR SIN ERRORES:
1. Ve a Shopify Admin > Products > Inventory
2. Click en "Import"
3. Selecciona el archivo generado
4. Shopify NO mostrará error de desajuste
5. Confirma la importación

✅ El archivo está optimizado para evitar conflictos.
"""
            self.log(instructions)
            
            if messagebox.askyesno("Éxito", 
                                  f"CSV generado sin conflictos!\n\n"
                                  f"Archivo: {output_filename}\n"
                                  f"Método: {handling_method}\n\n"
                                  f"¿Abrir carpeta?"):
                if os.name == 'nt':
                    os.startfile(self.output_dir)
            
        except Exception as e:
            self.log(f"Error: {str(e)}", "ERROR")
            messagebox.showerror("Error", str(e))
        finally:
            self.generate_btn.config(state='normal')
            self.progress['value'] = 0
    
    def generate_simple_csv(self):
        """Generar versión MÍNIMA del CSV - solo lo esencial"""
        if not self.input_file or not self.output_dir:
            messagebox.showwarning("Advertencia", "Selecciona archivo CSV y carpeta de salida")
            return
        
        try:
            self.log("\nGenerando versión SIMPLE...")
            
            df = pd.read_csv(self.input_file, encoding='utf-8-sig')
            
            # Corregir SKUs
            if 'Variant SKU' in df.columns:
                df['Variant SKU'] = df['Variant SKU'].apply(
                    lambda x: str(int(float(x))) if pd.notna(x) and x != '' else ''
                )
            
            # Crear CSV MÍNIMO - solo columnas esenciales
            simple_data = []
            
            for idx, row in df.iterrows():
                sku = str(row.get('Variant SKU', '')).strip()
                if not sku or sku == 'nan':
                    continue
                
                inventory = 0
                if 'Variant Inventory Qty' in row:
                    try:
                        inventory = int(float(row['Variant Inventory Qty']))
                    except:
                        inventory = 0
                
                simple_row = {
                    'SKU': sku,
                    'Location': self.location_entry.get().strip(),
                    'On hand (new)': inventory
                }
                
                simple_data.append(simple_row)
            
            simple_df = pd.DataFrame(simple_data)
            
            # Guardar
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            simple_file = os.path.join(self.output_dir, f"inventory_SIMPLE_{timestamp}.csv")
            simple_df.to_csv(simple_file, index=False, encoding='utf-8-sig')
            
            self.log(f"✅ CSV SIMPLE generado: {os.path.basename(simple_file)}", "SUCCESS")
            self.log("  Solo contiene: SKU, Location, On hand (new)", "SUCCESS")
            
            messagebox.showinfo("Éxito", 
                              f"CSV Simple generado!\n\n"
                              f"Solo columnas esenciales:\n"
                              f"- SKU\n"
                              f"- Location\n"
                              f"- On hand (new)")
            
        except Exception as e:
            self.log(f"Error: {str(e)}", "ERROR")
    
    def show_summary(self):
        """Mostrar resumen"""
        if self.products_df is None:
            messagebox.showinfo("Info", "Primero carga un archivo CSV")
            return
        
        summary = f"""
RESUMEN DE DATOS
{'='*40}

Archivo: {os.path.basename(self.input_file)}
Total filas: {len(self.products_df)}

CONFIGURACIÓN ACTUAL:
- Ubicación: {self.location_entry.get()}
- Método On hand: {self.current_handling.get()}
- Incluir ceros: {self.include_zero.get()}

INVENTARIO:
- Total: {self.products_df['Variant Inventory Qty'].sum() if 'Variant Inventory Qty' in self.products_df else 0}
- Con stock: {(self.products_df['Variant Inventory Qty'] > 0).sum() if 'Variant Inventory Qty' in self.products_df else 0}

RECOMENDACIÓN:
Use "ELIMINAR columna On hand (current)"
para evitar conflictos.
"""
        
        messagebox.showinfo("Resumen", summary)
    
    def preview_data(self):
        """Vista previa"""
        if self.products_df is None:
            return
        
        preview_window = tk.Toplevel(self.root)
        preview_window.title("Vista Previa")
        preview_window.geometry("800x400")
        
        text = scrolledtext.ScrolledText(preview_window)
        text.pack(fill='both', expand=True)
        
        # Mostrar primeras filas
        text.insert('1.0', "PRIMERAS 10 FILAS:\n\n")
        
        for idx, row in self.products_df.head(10).iterrows():
            text.insert(tk.END, f"Fila {idx+1}:\n")
            text.insert(tk.END, f"  SKU: {row.get('Variant SKU', '')}\n")
            text.insert(tk.END, f"  Inventario: {row.get('Variant Inventory Qty', 0)}\n")
            text.insert(tk.END, f"  Talla: {row.get('Option1 Value', '')}\n")
            text.insert(tk.END, "-"*40 + "\n")


def main():
    root = tk.Tk()
    app = ShopifyInventoryImporter(root)
    root.mainloop()

if __name__ == "__main__":
    main()