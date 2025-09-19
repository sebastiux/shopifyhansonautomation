import pandas as pd
import os
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import numpy as np

class ShopifyCSVGenerator:
    def __init__(self, root):
        self.root = root
        self.root.title("Generador CSV Shopify - Palacio FW25")
        self.root.geometry("1000x700")
        
        self.excel_file = None
        self.output_dir = None
        self.df_mujer = None
        self.df_hombre = None
        self.df_accesorios = None
        
        self.create_widgets()
        
    def create_widgets(self):
        # Frame principal
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill='both', expand=True)
        
        # Título
        ttk.Label(main_frame, text="GENERADOR CSV SHOPIFY - CON LINKS DE IMAGEN", 
                 font=('Arial', 16, 'bold')).pack(pady=10)
        
        description = """
        Este programa:
        • Agrupa productos por MODELO HANSON
        • Suma las existencias de todas las tallas
        • Genera CSV con estructura de variantes para Shopify
        • Incluye los links de imagen que ya agregaste
        """
        ttk.Label(main_frame, text=description, font=('Arial', 10)).pack(pady=5)
        
        # Frame de archivo
        file_frame = ttk.LabelFrame(main_frame, text="1. Archivo Excel con Links de Imagen", padding="10")
        file_frame.pack(fill='x', pady=10)
        
        self.file_label = ttk.Label(file_frame, text="No se ha seleccionado archivo", 
                                   relief=tk.SUNKEN, width=60)
        self.file_label.pack(side='left', padx=5)
        
        ttk.Button(file_frame, text="📁 Seleccionar Excel", 
                  command=self.load_excel_file).pack(side='left', padx=5)
        
        ttk.Button(file_frame, text="👁️ Vista Previa", 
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
        config_frame = ttk.LabelFrame(main_frame, text="3. Configuración de Shopify", padding="10")
        config_frame.pack(fill='x', pady=10)
        
        # Grid de configuración
        ttk.Label(config_frame, text="Vendor:").grid(row=0, column=0, sticky='w', pady=3)
        self.vendor_entry = ttk.Entry(config_frame, width=40)
        self.vendor_entry.insert(0, "Palacio de Hierro")
        self.vendor_entry.grid(row=0, column=1, pady=3)
        
        ttk.Label(config_frame, text="Tags:").grid(row=1, column=0, sticky='w', pady=3)
        self.tags_entry = ttk.Entry(config_frame, width=40)
        self.tags_entry.insert(0, "FW25, Nueva Colección")
        self.tags_entry.grid(row=1, column=1, pady=3)
        
        ttk.Label(config_frame, text="Precio de comparación (+%):").grid(row=2, column=0, sticky='w', pady=3)
        self.compare_price_percent = ttk.Entry(config_frame, width=10)
        self.compare_price_percent.insert(0, "20")
        self.compare_price_percent.grid(row=2, column=1, sticky='w', pady=3)
        ttk.Label(config_frame, text="(dejar 0 para no agregar)").grid(row=2, column=2, sticky='w', pady=3)
        
        # Opciones
        self.published_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(config_frame, text="Publicar productos automáticamente", 
                       variable=self.published_var).grid(row=3, column=0, columnspan=2, sticky='w', pady=5)
        
        self.track_inventory = tk.BooleanVar(value=True)
        ttk.Checkbutton(config_frame, text="Rastrear inventario", 
                       variable=self.track_inventory).grid(row=4, column=0, columnspan=2, sticky='w', pady=5)
        
        self.generate_seo = tk.BooleanVar(value=True)
        ttk.Checkbutton(config_frame, text="Generar SEO automáticamente", 
                       variable=self.generate_seo).grid(row=5, column=0, columnspan=2, sticky='w', pady=5)
        
        # Botones de acción
        action_frame = ttk.Frame(main_frame)
        action_frame.pack(pady=15)
        
        self.generate_btn = ttk.Button(action_frame, 
                                      text="🚀 GENERAR CSV SHOPIFY", 
                                      command=self.generate_shopify_csv,
                                      style='Accent.TButton')
        self.generate_btn.pack(side='left', padx=5)
        
        ttk.Button(action_frame, text="📊 Ver Resumen", 
                  command=self.show_summary).pack(side='left', padx=5)
        
        ttk.Button(action_frame, text="✅ Validar Datos", 
                  command=self.validate_data).pack(side='left', padx=5)
        
        # Progress bar
        self.progress = ttk.Progressbar(main_frame, mode='determinate')
        self.progress.pack(fill='x', pady=5)
        
        # Log
        log_frame = ttk.LabelFrame(main_frame, text="Log de Proceso", padding="5")
        log_frame.pack(fill='both', expand=True)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=10)
        self.log_text.pack(fill='both', expand=True)
    
    def log(self, message, level="INFO"):
        """Agregar mensaje al log"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        prefix = "✓" if level == "SUCCESS" else "⚠" if level == "WARNING" else "❌" if level == "ERROR" else "•"
        self.log_text.insert(tk.END, f"[{timestamp}] {prefix} {message}\n")
        self.log_text.see(tk.END)
        self.root.update()
    
    def load_excel_file(self):
        """Cargar archivo Excel con links de imagen"""
        filename = filedialog.askopenfilename(
            title="Seleccionar archivo Excel con links de imagen",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        
        if filename:
            try:
                self.excel_file = filename
                self.file_label.config(text=os.path.basename(filename))
                self.log(f"Cargando archivo: {os.path.basename(filename)}")
                
                # Cargar cada hoja con headers en fila 2
                self.df_mujer = pd.read_excel(filename, sheet_name='MUJER', header=2)
                self.df_hombre = pd.read_excel(filename, sheet_name='HOMBRE', header=2)
                self.df_accesorios = pd.read_excel(filename, sheet_name='ACCESORIOS', header=2)
                
                # Limpiar y procesar DataFrames
                for df, name in [(self.df_mujer, 'MUJER'), 
                                (self.df_hombre, 'HOMBRE'), 
                                (self.df_accesorios, 'ACCESORIOS')]:
                    if df is not None:
                        # Limpiar nombres de columnas
                        df.columns = df.columns.str.strip()
                        
                        # Renombrar columnas
                        column_mapping = {
                            'Modelo\r\nHanson': 'Modelo_Hanson',
                            'Modelo\nHanson': 'Modelo_Hanson',
                            'SKU\r\nHanson': 'SKU_Hanson',
                            'SKU\nHanson': 'SKU_Hanson',
                            'SKU\r\nPalacio': 'SKU_Palacio',
                            'SKU\nPalacio': 'SKU_Palacio',
                            'SKU Generico': 'SKU_Generico',
                            'Nombre Hanson': 'Nombre_Hanson',
                            'Nombre PH': 'Nombre_PH',
                            'Descripción': 'Descripcion',
                            'Composición y Cuidado': 'Composicion_Cuidado',
                            'Tallaje\r\nPalacio': 'Talla',
                            'Tallaje\nPalacio': 'Talla',
                            'Disponibilidad en tienda': 'Stock',
                            ' PRECIO ': 'Precio',
                            'PRECIO': 'Precio',
                            'Link imagen': 'Link_Imagen',
                            'Clase (bolsa, Guantes, Bufanda)': 'Clase'
                        }
                        df.rename(columns=column_mapping, inplace=True)
                        
                        # Contar productos únicos por Modelo Hanson
                        unique_models = df['Modelo_Hanson'].dropna().nunique()
                        total_rows = len(df)
                        
                        # Verificar columna de imagen
                        has_images = df['Link_Imagen'].notna().sum() if 'Link_Imagen' in df.columns else 0
                        
                        self.log(f"{name}: {unique_models} productos únicos, {total_rows} variantes, {has_images} con imagen", "SUCCESS")
                
                self.log("✅ Archivo cargado correctamente", "SUCCESS")
                
            except Exception as e:
                messagebox.showerror("Error", f"Error al cargar archivo: {str(e)}")
                self.log(f"Error: {str(e)}", "ERROR")
    
    def select_output_dir(self):
        """Seleccionar directorio de salida"""
        directory = filedialog.askdirectory(title="Seleccionar carpeta de salida")
        if directory:
            self.output_dir = directory
            self.output_label.config(text=directory)
            self.log(f"Carpeta de salida: {directory}", "SUCCESS")
    
    def generate_shopify_csv(self):
        """Generar CSV en formato Shopify agrupando por Modelo Hanson"""
        if not self.excel_file or not self.output_dir:
            messagebox.showwarning("Advertencia", "Selecciona archivo Excel y carpeta de salida")
            return
        
        try:
            self.generate_btn.config(state='disabled')
            self.progress['value'] = 0
            
            self.log("="*60)
            self.log("GENERANDO CSV PARA SHOPIFY")
            self.log("="*60)
            
            shopify_rows = []
            total_products = 0
            
            # Procesar cada categoría
            categories = [
                ('MUJER', self.df_mujer),
                ('HOMBRE', self.df_hombre),
                ('ACCESORIOS', self.df_accesorios)
            ]
            
            for category_name, df in categories:
                if df is None or df.empty:
                    continue
                
                self.log(f"\nProcesando {category_name}...")
                
                # Filtrar filas válidas (con Modelo Hanson)
                df_valid = df[df['Modelo_Hanson'].notna()].copy()
                
                # Agrupar por Modelo Hanson
                grouped = df_valid.groupby('Modelo_Hanson', dropna=False)
                
                for modelo_hanson, group in grouped:
                    if pd.isna(modelo_hanson) or str(modelo_hanson).strip() == '':
                        continue
                    
                    total_products += 1
                    
                    # Ordenar grupo por talla si existe
                    if 'Talla' in group.columns:
                        group = group.sort_values('Talla')
                    
                    # Primera fila tiene toda la información del producto
                    first_variant = True
                    
                    # Calcular stock total sumando todas las variantes
                    total_stock = group['Stock'].sum() if 'Stock' in group.columns else 0
                    
                    # Obtener imagen del primer registro que tenga
                    imagen_url = None
                    for _, row in group.iterrows():
                        if pd.notna(row.get('Link_Imagen', '')):
                            imagen_url = row['Link_Imagen']
                            break
                    
                    # Procesar cada variante (talla)
                    for idx, row in group.iterrows():
                        shopify_row = self.create_shopify_row(
                            row, 
                            category_name, 
                            modelo_hanson,
                            is_first_variant=first_variant,
                            image_url=imagen_url,
                            total_stock=total_stock
                        )
                        shopify_rows.append(shopify_row)
                        first_variant = False
                    
                    # Actualizar progreso
                    self.progress['value'] = (total_products / (len(grouped) * 3)) * 100
                
                self.log(f"✓ {category_name}: {len(grouped)} productos procesados")
            
            # Crear DataFrame de Shopify
            shopify_df = pd.DataFrame(shopify_rows)
            
            # Ordenar columnas según template de Shopify
            shopify_columns = [
                'Handle', 'Title', 'Body (HTML)', 'Vendor', 'Product Category',
                'Type', 'Tags', 'Published', 'Option1 Name', 'Option1 Value',
                'Option2 Name', 'Option2 Value', 'Option3 Name', 'Option3 Value',
                'Variant SKU', 'Variant Grams', 'Variant Inventory Tracker',
                'Variant Inventory Qty', 'Variant Inventory Policy',
                'Variant Fulfillment Service', 'Variant Price', 'Variant Compare At Price',
                'Variant Requires Shipping', 'Variant Taxable', 'Variant Barcode',
                'Image Src', 'Image Position', 'Image Alt Text', 'Gift Card',
                'SEO Title', 'SEO Description', 'Google Shopping / Google Product Category',
                'Google Shopping / Gender', 'Google Shopping / Age Group',
                'Google Shopping / MPN', 'Google Shopping / Condition',
                'Google Shopping / Custom Product', 'Variant Image',
                'Variant Weight Unit', 'Variant Tax Code', 'Cost per item',
                'Included / United States', 'Price / United States',
                'Compare At Price / United States', 'Included / International',
                'Price / International', 'Compare At Price / International', 'Status'
            ]
            
            # Asegurar que todas las columnas existan
            for col in shopify_columns:
                if col not in shopify_df.columns:
                    shopify_df[col] = ''
            
            shopify_df = shopify_df[shopify_columns]
            
            # Guardar CSV
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            csv_filename = f"shopify_import_{timestamp}.csv"
            csv_path = os.path.join(self.output_dir, csv_filename)
            
            shopify_df.to_csv(csv_path, index=False, encoding='utf-8-sig')
            
            # Generar reporte
            self.generate_report(shopify_df, csv_filename, total_products)
            
            self.progress['value'] = 100
            
            self.log("="*60)
            self.log(f"✅ CSV GENERADO EXITOSAMENTE", "SUCCESS")
            self.log(f"📁 Archivo: {csv_filename}", "SUCCESS")
            self.log(f"📦 Productos únicos: {total_products}", "SUCCESS")
            self.log(f"📝 Total de filas: {len(shopify_df)}", "SUCCESS")
            self.log("="*60)
            
            # Preguntar si abrir carpeta
            if messagebox.askyesno("Proceso Completado", 
                                  f"CSV generado exitosamente!\n\n"
                                  f"• Productos: {total_products}\n"
                                  f"• Variantes: {len(shopify_df)}\n\n"
                                  f"¿Deseas abrir la carpeta de salida?"):
                if os.name == 'nt':
                    os.startfile(self.output_dir)
            
        except Exception as e:
            self.log(f"Error: {str(e)}", "ERROR")
            messagebox.showerror("Error", f"Error al generar CSV: {str(e)}")
            import traceback
            self.log(traceback.format_exc(), "ERROR")
        finally:
            self.generate_btn.config(state='normal')
            self.progress['value'] = 0
    
    def create_shopify_row(self, variant_row, category, modelo_hanson, is_first_variant, image_url, total_stock):
        """Crear una fila para Shopify"""
        row = {}
        
        # Handle único basado en Modelo Hanson
        handle = self.sanitize_handle(str(modelo_hanson))
        row['Handle'] = handle
        
        # Información que solo va en la primera variante
        if is_first_variant:
            # Título
            nombre_ph = variant_row.get('Nombre_PH', '')
            nombre_hanson = variant_row.get('Nombre_Hanson', '')
            row['Title'] = nombre_ph if pd.notna(nombre_ph) else nombre_hanson
            
            # Descripción HTML
            descripcion = variant_row.get('Descripcion', '')
            detalles = variant_row.get('Detalles', '')
            composicion = variant_row.get('Composicion_Cuidado', '')
            
            body_html = ""
            if pd.notna(descripcion) and str(descripcion).strip():
                body_html += f"<p>{descripcion}</p>"
            if pd.notna(detalles) and str(detalles).strip():
                body_html += f"<p><strong>Detalles:</strong> {detalles}</p>"
            if pd.notna(composicion) and str(composicion).strip():
                body_html += f"<p><strong>Composición y Cuidado:</strong> {composicion}</p>"
            
            # Agregar información del stock total
            body_html += f"<p><strong>Stock Total:</strong> {int(total_stock)} unidades disponibles</p>"
            
            row['Body (HTML)'] = body_html
            
            # Vendor y categoría
            row['Vendor'] = self.vendor_entry.get()
            row['Product Category'] = category
            row['Type'] = variant_row.get('Clase', category)
            
            # Tags
            tags = [self.tags_entry.get()]
            tags.append(category)
            if pd.notna(variant_row.get('Clase')):
                tags.append(str(variant_row.get('Clase')))
            tags.append(f"Modelo_{modelo_hanson}")
            row['Tags'] = ', '.join(tags)
            
            # Published
            row['Published'] = 'TRUE' if self.published_var.get() else 'FALSE'
            
            # Imagen
            if image_url and pd.notna(image_url):
                row['Image Src'] = str(image_url).strip()
                row['Image Position'] = '1'
                row['Image Alt Text'] = row['Title']
            
            # SEO
            if self.generate_seo.get():
                row['SEO Title'] = f"{row['Title']} - {modelo_hanson}"[:70]
                row['SEO Description'] = f"{descripcion[:150] if pd.notna(descripcion) else row['Title']}"
            
            # Google Shopping
            row['Google Shopping / Gender'] = 'female' if category == 'MUJER' else 'male' if category == 'HOMBRE' else 'unisex'
            row['Google Shopping / Age Group'] = 'adult'
            row['Google Shopping / Condition'] = 'new'
            row['Google Shopping / MPN'] = modelo_hanson
            
            # Status
            row['Status'] = 'active'
            
            # Gift card
            row['Gift Card'] = 'FALSE'
        
        # Información de variante (siempre se llena para cada talla)
        
        # Opciones de variante
        row['Option1 Name'] = 'Talla' if is_first_variant else ''
        talla = variant_row.get('Talla', 'Única')
        row['Option1 Value'] = talla if pd.notna(talla) else 'Única'
        
        # Color como Option2 si existe
        color = variant_row.get('Color', '')
        if pd.notna(color) and str(color).strip():
            row['Option2 Name'] = 'Color' if is_first_variant else ''
            row['Option2 Value'] = str(color).strip()
        
        # SKU de la variante (SKU único por talla)
        sku_palacio = variant_row.get('SKU_Palacio', '')
        sku_hanson = variant_row.get('SKU_Hanson', '')
        row['Variant SKU'] = str(sku_palacio) if pd.notna(sku_palacio) else str(sku_hanson)
        
        # Precio
        precio = variant_row.get('Precio', '0')
        precio_clean = self.clean_price(precio)
        row['Variant Price'] = precio_clean
        
        # Precio de comparación
        try:
            compare_percent = float(self.compare_price_percent.get())
            if compare_percent > 0 and precio_clean:
                compare_price = float(precio_clean) * (1 + compare_percent/100)
                row['Variant Compare At Price'] = f"{compare_price:.2f}"
        except:
            pass
        
        # Inventario de esta variante específica
        stock = variant_row.get('Stock', 0)
        try:
            stock_num = int(float(stock)) if pd.notna(stock) else 0
        except:
            stock_num = 0
        
        row['Variant Inventory Qty'] = stock_num
        row['Variant Inventory Policy'] = 'deny'
        row['Variant Inventory Tracker'] = 'shopify' if self.track_inventory.get() else ''
        
        # Código de barras
        row['Variant Barcode'] = str(sku_hanson) if pd.notna(sku_hanson) else ''
        
        # Peso
        peso = variant_row.get('Peso', '')
        if pd.notna(peso):
            try:
                row['Variant Grams'] = float(peso)
            except:
                row['Variant Grams'] = 0
        row['Variant Weight Unit'] = 'g'
        
        # Configuración de envío y taxes
        row['Variant Fulfillment Service'] = 'manual'
        row['Variant Requires Shipping'] = 'TRUE'
        row['Variant Taxable'] = 'TRUE'
        
        return row
    
    def clean_price(self, price):
        """Limpiar y formatear precio"""
        if pd.isna(price):
            return "0"
        
        price_str = str(price)
        # Eliminar símbolos de moneda y espacios
        price_str = price_str.replace('$', '').replace(',', '').replace(' ', '')
        
        try:
            price_float = float(price_str)
            return f"{price_float:.2f}"
        except:
            return "0"
    
    def sanitize_handle(self, text):
        """Crear handle válido para Shopify"""
        import re
        # Convertir a minúsculas
        handle = text.lower()
        # Reemplazar caracteres especiales
        handle = re.sub(r'[^a-z0-9]+', '-', handle)
        # Eliminar guiones múltiples
        handle = re.sub(r'-+', '-', handle)
        # Eliminar guiones al inicio y final
        handle = handle.strip('-')
        return handle
    
    def generate_report(self, df, filename, total_products):
        """Generar reporte detallado"""
        try:
            report_path = os.path.join(self.output_dir, f"reporte_{filename.replace('.csv', '.txt')}")
            
            with open(report_path, 'w', encoding='utf-8') as f:
                f.write("REPORTE DE GENERACIÓN CSV SHOPIFY\n")
                f.write("=" * 60 + "\n\n")
                f.write(f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"Archivo generado: {filename}\n\n")
                
                f.write("RESUMEN:\n")
                f.write("-" * 30 + "\n")
                f.write(f"• Productos únicos (Modelo Hanson): {total_products}\n")
                f.write(f"• Total de variantes: {len(df)}\n")
                f.write(f"• Con imagen: {df['Image Src'].notna().sum()}\n")
                f.write(f"• Con precio: {(df['Variant Price'] != '0').sum()}\n")
                f.write(f"• Con inventario: {(df['Variant Inventory Qty'] > 0).sum()}\n\n")
                
                # Stock total
                total_inventory = df['Variant Inventory Qty'].sum()
                f.write(f"• Stock total sumado: {int(total_inventory)} unidades\n\n")
                
                f.write("DISTRIBUCIÓN POR CATEGORÍA:\n")
                f.write("-" * 30 + "\n")
                category_counts = df.groupby('Product Category')['Handle'].nunique()
                for cat, count in category_counts.items():
                    f.write(f"• {cat}: {count} productos\n")
                
                # Productos sin imagen
                no_image = df[df['Image Src'].isna() | (df['Image Src'] == '')]['Handle'].unique()
                if len(no_image) > 0:
                    f.write(f"\n⚠️ PRODUCTOS SIN IMAGEN ({len(no_image)}):\n")
                    f.write("-" * 30 + "\n")
                    for handle in no_image[:10]:  # Mostrar máximo 10
                        f.write(f"• {handle}\n")
                    if len(no_image) > 10:
                        f.write(f"... y {len(no_image) - 10} más\n")
                
                f.write("\n✅ LISTO PARA IMPORTAR EN SHOPIFY\n")
                f.write("-" * 30 + "\n")
                f.write("1. Ve a Shopify Admin > Productos\n")
                f.write("2. Click en 'Importar'\n")
                f.write("3. Selecciona este archivo CSV\n")
                f.write("4. Revisa el mapeo de columnas\n")
                f.write("5. Importa los productos\n")
            
            self.log(f"✓ Reporte generado: {os.path.basename(report_path)}", "SUCCESS")
            
        except Exception as e:
            self.log(f"Error generando reporte: {str(e)}", "WARNING")
    
    def show_summary(self):
        """Mostrar resumen de productos"""
        if not all([self.df_mujer is not None, 
                   self.df_hombre is not None, 
                   self.df_accesorios is not None]):
            messagebox.showinfo("Info", "Primero carga un archivo Excel")
            return
        
        summary = "RESUMEN DE PRODUCTOS\n" + "="*40 + "\n\n"
        
        total_products = 0
        total_variants = 0
        total_stock = 0
        
        for name, df in [('MUJER', self.df_mujer), 
                        ('HOMBRE', self.df_hombre), 
                        ('ACCESORIOS', self.df_accesorios)]:
            if df is not None and not df.empty:
                df_valid = df[df['Modelo_Hanson'].notna()]
                unique = df_valid['Modelo_Hanson'].nunique()
                variants = len(df_valid)
                stock = df_valid['Stock'].sum() if 'Stock' in df_valid.columns else 0
                
                summary += f"{name}:\n"
                summary += f"  • Productos únicos: {unique}\n"
                summary += f"  • Variantes (tallas): {variants}\n"
                summary += f"  • Stock total: {int(stock)} unidades\n"
                summary += f"  • Con imagen: {df_valid['Link_Imagen'].notna().sum() if 'Link_Imagen' in df_valid.columns else 0}\n\n"
                
                total_products += unique
                total_variants += variants
                total_stock += stock
        
        summary += f"TOTAL GENERAL:\n"
        summary += f"  • Productos únicos: {total_products}\n"
        summary += f"  • Total variantes: {total_variants}\n"
        summary += f"  • Stock total: {int(total_stock)} unidades\n"
        
        self.log(summary)
        messagebox.showinfo("Resumen", summary)
    
    def validate_data(self):
        """Validar datos antes de generar CSV"""
        issues = []
        warnings = []
        
        for name, df in [('MUJER', self.df_mujer), 
                        ('HOMBRE', self.df_hombre), 
                        ('ACCESORIOS', self.df_accesorios)]:
            if df is not None and not df.empty:
                df_valid = df[df['Modelo_Hanson'].notna()]
                
                # Verificar campos críticos
                if 'SKU_Palacio' not in df_valid.columns and 'SKU_Hanson' not in df_valid.columns:
                    issues.append(f"❌ {name}: Sin columnas de SKU")
                
                # SKUs vacíos
                if 'SKU_Palacio' in df_valid.columns:
                    empty_skus = df_valid['SKU_Palacio'].isna().sum()
                    if empty_skus > 0:
                        warnings.append(f"⚠️ {name}: {empty_skus} variantes sin SKU Palacio")
                
                # Precios vacíos
                if 'Precio' in df_valid.columns:
                    empty_prices = df_valid['Precio'].isna().sum()
                    if empty_prices > 0:
                        warnings.append(f"⚠️ {name}: {empty_prices} variantes sin precio")
                
                # Imágenes
                if 'Link_Imagen' in df_valid.columns:
                    no_images = df_valid.groupby('Modelo_Hanson')['Link_Imagen'].apply(
                        lambda x: x.notna().sum() == 0
                    ).sum()
                    if no_images > 0:
                        warnings.append(f"⚠️ {name}: {no_images} productos sin imagen")
        
        # Mostrar resultados
        if issues or warnings:
            message = ""
            if issues:
                message += "ERRORES CRÍTICOS:\n" + "\n".join(issues) + "\n\n"
            if warnings:
                message += "ADVERTENCIAS:\n" + "\n".join(warnings)
            
            messagebox.showwarning("Validación", message)
            self.log(message, "WARNING")
        else:
            messagebox.showinfo("Validación", "✅ Todos los datos están correctos")
            self.log("✅ Validación exitosa", "SUCCESS")
    
    def preview_data(self):
        """Vista previa de datos"""
        if not self.df_mujer:
            messagebox.showinfo("Info", "Primero carga un archivo Excel")
            return
        
        # Crear ventana de vista previa
        preview_window = tk.Toplevel(self.root)
        preview_window.title("Vista Previa de Datos")
        preview_window.geometry("1200x600")
        
        # Notebook para pestañas
        notebook = ttk.Notebook(preview_window)
        notebook.pack(fill='both', expand=True, padx=5, pady=5)
        
        # Crear pestaña para cada categoría
        for name, df in [('MUJER', self.df_mujer), 
                        ('HOMBRE', self.df_hombre), 
                        ('ACCESORIOS', self.df_accesorios)]:
            if df is not None and not df.empty:
                frame = ttk.Frame(notebook)
                notebook.add(frame, text=name)
                
                # Crear Treeview
                tree_frame = ttk.Frame(frame)
                tree_frame.pack(fill='both', expand=True)
                
                # Columnas a mostrar
                columns = ['Modelo_Hanson', 'SKU_Palacio', 'Nombre_PH', 'Talla', 
                          'Stock', 'Precio', 'Link_Imagen']
                
                tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=20)
                
                for col in columns:
                    tree.heading(col, text=col)
                    tree.column(col, width=150)
                
                # Scrollbars
                vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
                hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=tree.xview)
                tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
                
                # Llenar datos (primeras 100 filas)
                df_preview = df.head(100)
                for idx, row in df_preview.iterrows():
                    values = []
                    for col in columns:
                        val = row.get(col, '')
                        if pd.notna(val):
                            values.append(str(val)[:50])  # Limitar longitud
                        else:
                            values.append('')
                    tree.insert('', 'end', values=values)
                
                # Layout
                tree.grid(row=0, column=0, sticky='nsew')
                vsb.grid(row=0, column=1, sticky='ns')
                hsb.grid(row=1, column=0, sticky='ew')
                
                tree_frame.grid_rowconfigure(0, weight=1)
                tree_frame.grid_columnconfigure(0, weight=1)

def main():
    root = tk.Tk()
    app = ShopifyCSVGenerator(root)
    root.mainloop()

if __name__ == "__main__":
    main()