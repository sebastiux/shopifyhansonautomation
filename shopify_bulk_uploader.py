import pandas as pd
import os
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import numpy as np
import re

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
        self.handle_cache = {}
        
        self.create_widgets()
        
    def create_widgets(self):
        # Frame principal
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill='both', expand=True)
        
        # Título
        ttk.Label(main_frame, text="GENERADOR CSV SHOPIFY - MÚLTIPLES IMÁGENES (3 MAX)", 
                 font=('Arial', 16, 'bold')).pack(pady=10)
        
        description = """
        Este programa:
        • Agrupa productos por MODELO HANSON
        • Usa SKU HANSON como identificador principal ✅
        • Detecta hasta 3 imágenes consecutivas por producto 🖼️
        • Genera CSV con estructura de variantes para Shopify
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
        self.vendor_entry.insert(0, "Pieles Hanson")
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
        
        # Nuevo: Opción para manejar productos existentes
        ttk.Label(config_frame, text="Manejo de productos:").grid(row=3, column=0, sticky='w', pady=3)
        self.product_mode = ttk.Combobox(config_frame, width=30, state='readonly')
        self.product_mode['values'] = ('Crear nuevos productos', 'Actualizar existentes (usar SKU como handle)')
        self.product_mode.set('Crear nuevos productos')
        self.product_mode.grid(row=3, column=1, pady=3)
        
        # Opciones
        self.published_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(config_frame, text="Publicar productos automáticamente", 
                       variable=self.published_var).grid(row=4, column=0, columnspan=2, sticky='w', pady=5)
        
        self.track_inventory = tk.BooleanVar(value=True)
        ttk.Checkbutton(config_frame, text="Rastrear inventario", 
                       variable=self.track_inventory).grid(row=5, column=0, columnspan=2, sticky='w', pady=5)
        
        self.generate_seo = tk.BooleanVar(value=True)
        ttk.Checkbutton(config_frame, text="Generar SEO automáticamente", 
                       variable=self.generate_seo).grid(row=6, column=0, columnspan=2, sticky='w', pady=5)
        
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
    
    def normalize_column_name(self, col_name):
        """Normalizar nombre de columna removiendo saltos de línea y espacios extras"""
        if pd.isna(col_name):
            return col_name
        # Reemplazar saltos de línea con espacio
        normalized = str(col_name).replace('\r\n', ' ').replace('\n', ' ').replace('\r', ' ')
        # Limpiar espacios múltiples
        normalized = ' '.join(normalized.split())
        return normalized.strip()
    
    def find_first_image_column(self, df):
        """Encontrar la primera columna que contenga un link de imagen"""
        for col_idx, col in enumerate(df.columns):
            sample = df[col].dropna().head(5)
            if len(sample) > 0:
                for val in sample:
                    val_str = str(val)
                    if 'http' in val_str or 'www.' in val_str or '.com' in val_str or '.jpg' in val_str or '.png' in val_str:
                        return col_idx, col
        return None, None
    
    def get_image_columns_from_first(self, df):
        """Obtener la primera columna de imagen y las 3 siguientes"""
        first_img_idx, first_img_col = self.find_first_image_column(df)
        
        if first_img_idx is None:
            return []
        
        image_columns = []
        columns_list = list(df.columns)
        
        image_columns.append(first_img_col)
        
        for i in range(1, 4):
            next_idx = first_img_idx + i
            if next_idx < len(columns_list):
                next_col = columns_list[next_idx]
                sample = df[next_col].dropna().head(5)
                if len(sample) > 0:
                    has_url = False
                    for val in sample:
                        val_str = str(val)
                        if 'http' in val_str or 'www.' in val_str or '.com' in val_str or '.jpg' in val_str or '.png' in val_str:
                            has_url = True
                            break
                    if has_url:
                        image_columns.append(next_col)
        
        return image_columns
    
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
                
                # Procesar cada DataFrame
                for df, name in [(self.df_mujer, 'MUJER'), 
                                (self.df_hombre, 'HOMBRE'), 
                                (self.df_accesorios, 'ACCESORIOS')]:
                    if df is not None:
                        # Primero normalizar los nombres de columnas (remover saltos de línea)
                        df.columns = [self.normalize_column_name(col) for col in df.columns]
                        
                        # Luego aplicar el mapeo específico para cada hoja
                        if name == 'HOMBRE':
                            # Mapeo específico para HOMBRE
                            column_mapping = {
                                'Modelo Hanson': 'Modelo_Hanson',
                                'SKU Hanson': 'SKU_Hanson',
                                'SKU Palacio': 'SKU_Palacio',
                                'SKU Generico': 'SKU_Generico',
                                'Nombre': 'Nombre_Producto',  # Mapear Nombre a Nombre_Producto
                                'Descripción': 'Descripcion',
                                'Detalles': 'Detalles',
                                'Composición y Cuidado': 'Composicion_Cuidado',
                                'Tallaje Palacio': 'Talla',
                                'Disponibilidad en tienda': 'Stock',
                                'PRECIO': 'Precio',
                                'Clase (bolsa, Guantes, Bufanda)': 'Clase',
                                'Color': 'Color',
                                'Peso': 'Peso',
                                'Link imagen': 'Link_Imagen'
                            }
                        else:
                            # Mapeo para MUJER y ACCESORIOS
                            column_mapping = {
                                'Modelo Hanson': 'Modelo_Hanson',
                                'SKU Hanson': 'SKU_Hanson',
                                'SKU Palacio': 'SKU_Palacio',
                                'SKU Generico': 'SKU_Generico',
                                'Nombre Hanson': 'Nombre_Hanson',
                                'Nombre PH': 'Nombre_PH',
                                'Nombre': 'Nombre_Producto',  # Por si acaso
                                'Descripción': 'Descripcion',
                                'Detalles': 'Detalles',
                                'Composición y Cuidado': 'Composicion_Cuidado',
                                'Tallaje Palacio': 'Talla',
                                'Disponibilidad en tienda': 'Stock',
                                'PRECIO': 'Precio',
                                ' PRECIO ': 'Precio',
                                'Clase (bolsa, Guantes, Bufanda)': 'Clase',
                                'Color': 'Color',
                                'Peso': 'Peso'
                            }
                        
                        df.rename(columns=column_mapping, inplace=True)
                        
                        # Log de columnas encontradas
                        self.log(f"{name}: Columnas procesadas", "SUCCESS")
                        
                        # Verificar columnas críticas
                        if 'Modelo_Hanson' in df.columns:
                            unique_models = df['Modelo_Hanson'].dropna().nunique()
                            self.log(f"  • Modelos únicos: {unique_models}", "SUCCESS")
                        
                        # Verificar columna de nombre según la hoja
                        if name == 'HOMBRE' and 'Nombre_Producto' in df.columns:
                            nombres_validos = df['Nombre_Producto'].notna().sum()
                            self.log(f"  • Productos con nombre: {nombres_validos}", "SUCCESS")
                        elif 'Nombre_PH' in df.columns or 'Nombre_Hanson' in df.columns:
                            nombres_validos = 0
                            if 'Nombre_PH' in df.columns:
                                nombres_validos += df['Nombre_PH'].notna().sum()
                            if 'Nombre_Hanson' in df.columns:
                                nombres_validos += df['Nombre_Hanson'].notna().sum()
                            self.log(f"  • Productos con nombre: {nombres_validos}", "SUCCESS")
                        
                        # Encontrar columnas de imagen
                        image_cols = self.get_image_columns_from_first(df)
                        if image_cols:
                            self.log(f"  • Columnas de imagen detectadas: {len(image_cols)}", "SUCCESS")
                        else:
                            self.log(f"  • ⚠️ No se detectaron columnas de imagen", "WARNING")
                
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
    
    def get_or_create_handle(self, modelo_hanson, sku_hanson=None):
        """Obtener o crear un handle consistente para un producto"""
        if self.product_mode.get() == 'Actualizar existentes (usar SKU como handle)' and sku_hanson:
            handle = str(sku_hanson).strip()
        else:
            if modelo_hanson not in self.handle_cache:
                self.handle_cache[modelo_hanson] = self.sanitize_handle(str(modelo_hanson))
            handle = self.handle_cache[modelo_hanson]
        
        return handle
    
    def collect_product_images(self, group, df):
        """Recolectar hasta 3 imágenes consecutivas del producto"""
        images = []
        image_cols = self.get_image_columns_from_first(df)
        
        if not image_cols:
            return images
        
        for _, row in group.iterrows():
            for col in image_cols[:3]:
                if col in row.index:
                    img_url = row[col]
                    if pd.notna(img_url) and str(img_url).strip():
                        img_str = str(img_url).strip()
                        if ('http' in img_str or 'www.' in img_str) and img_str not in images:
                            images.append(img_str)
                            if len(images) >= 3:
                                return images
        
        return images
    
    def generate_shopify_csv(self):
        """Generar CSV en formato Shopify agrupando por Modelo Hanson"""
        if not self.excel_file or not self.output_dir:
            messagebox.showwarning("Advertencia", "Selecciona archivo Excel y carpeta de salida")
            return
        
        try:
            self.generate_btn.config(state='disabled')
            self.progress['value'] = 0
            self.handle_cache.clear()
            
            self.log("="*60)
            self.log("GENERANDO CSV PARA SHOPIFY CON MÚLTIPLES IMÁGENES")
            self.log("="*60)
            
            shopify_rows = []
            total_products = 0
            total_images_added = 0
            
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
                    
                    # Obtener el primer SKU_Hanson del grupo
                    first_sku = group['SKU_Hanson'].iloc[0] if 'SKU_Hanson' in group.columns else None
                    
                    # Obtener handle consistente
                    product_handle = self.get_or_create_handle(modelo_hanson, first_sku)
                    
                    # Ordenar grupo por talla si existe
                    if 'Talla' in group.columns:
                        group = group.sort_values('Talla')
                    
                    # Recolectar imágenes del producto
                    all_images = self.collect_product_images(group, df)
                    
                    if all_images:
                        total_images_added += len(all_images)
                        self.log(f"  • {modelo_hanson}: {len(all_images)} imagen(es) encontrada(s)")
                    
                    # Calcular stock total
                    total_stock = group['Stock'].sum() if 'Stock' in group.columns else 0
                    
                    # Variable para rastrear si ya agregamos las imágenes extra
                    images_added = False
                    
                    # Procesar cada variante (talla)
                    for variant_idx, (idx, row) in enumerate(group.iterrows()):
                        is_first_variant = (variant_idx == 0)
                        
                        if is_first_variant:
                            # Primera variante con primera imagen
                            shopify_row = self.create_shopify_row(
                                row, 
                                category_name, 
                                modelo_hanson,
                                product_handle,
                                is_first_variant=True,
                                image_url=all_images[0] if all_images else None,
                                image_position=1,
                                total_stock=total_stock
                            )
                            shopify_rows.append(shopify_row)
                            
                            # Agregar filas para imágenes adicionales
                            if not images_added and len(all_images) > 1:
                                for img_idx, img_url in enumerate(all_images[1:], start=2):
                                    image_row = self.create_image_row(
                                        product_handle,
                                        img_url,
                                        img_idx
                                    )
                                    shopify_rows.append(image_row)
                                images_added = True
                        else:
                            # Variantes adicionales
                            shopify_row = self.create_shopify_row(
                                row, 
                                category_name, 
                                modelo_hanson,
                                product_handle,
                                is_first_variant=False,
                                image_url=None,
                                image_position=None,
                                total_stock=total_stock
                            )
                            shopify_rows.append(shopify_row)
                    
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
            mode_suffix = "update" if self.product_mode.get() == 'Actualizar existentes (usar SKU como handle)' else "new"
            csv_filename = f"shopify_import_HANSON_{mode_suffix}_{timestamp}.csv"
            csv_path = os.path.join(self.output_dir, csv_filename)
            
            shopify_df.to_csv(csv_path, index=False, encoding='utf-8-sig')
            
            # Generar reporte
            self.generate_report(shopify_df, csv_filename, total_products, total_images_added)
            
            self.progress['value'] = 100
            
            self.log("="*60)
            self.log(f"✅ CSV GENERADO EXITOSAMENTE", "SUCCESS")
            self.log(f"📁 Archivo: {csv_filename}", "SUCCESS")
            self.log(f"📦 Productos únicos: {total_products}", "SUCCESS")
            self.log(f"🖼️ Total de imágenes: {total_images_added}", "SUCCESS")
            self.log(f"📝 Total de filas: {len(shopify_df)}", "SUCCESS")
            self.log(f"⚙️ Modo: {self.product_mode.get()}", "SUCCESS")
            self.log("="*60)
            
            # Preguntar si abrir carpeta
            if messagebox.askyesno("Proceso Completado", 
                                  f"CSV generado exitosamente!\n\n"
                                  f"• Productos: {total_products}\n"
                                  f"• Imágenes totales: {total_images_added}\n"
                                  f"• Filas totales: {len(shopify_df)}\n"
                                  f"• Modo: {self.product_mode.get()}\n\n"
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
    
    def create_image_row(self, handle, image_url, position):
        """Crear fila solo para imagen adicional"""
        row = {}
        row['Handle'] = handle
        row['Image Src'] = str(image_url).strip()
        row['Image Position'] = str(position)
        return row
    
    def create_shopify_row(self, variant_row, category, modelo_hanson, handle, is_first_variant, 
                          image_url=None, image_position=None, total_stock=0):
        """Crear una fila para Shopify con SKU HANSON como principal"""
        row = {}
        
        # Handle único
        row['Handle'] = handle
        
        # Información que solo va en la primera variante
        if is_first_variant:
            # TÍTULO - LÓGICA CORREGIDA PARA CADA CATEGORÍA
            if category == 'HOMBRE':
                # Para HOMBRE, usar la columna Nombre_Producto (mapeada desde "Nombre")
                nombre = variant_row.get('Nombre_Producto', '')
                if pd.notna(nombre) and str(nombre).strip():
                    row['Title'] = str(nombre).strip()
                else:
                    # Si no hay nombre, usar la clase o modelo como fallback
                    clase = variant_row.get('Clase', '')
                    if pd.notna(clase) and str(clase).strip():
                        row['Title'] = f"{clase} {category} - {modelo_hanson}"
                    else:
                        row['Title'] = f"Producto {category} - {modelo_hanson}"
            else:
                # Para MUJER y ACCESORIOS, usar Nombre_Hanson o Nombre_PH
                nombre_hanson = variant_row.get('Nombre_Hanson', '')
                nombre_ph = variant_row.get('Nombre_PH', '')
                nombre_producto = variant_row.get('Nombre_Producto', '')
                
                if pd.notna(nombre_hanson) and str(nombre_hanson).strip():
                    row['Title'] = str(nombre_hanson).strip()
                elif pd.notna(nombre_ph) and str(nombre_ph).strip():
                    row['Title'] = str(nombre_ph).strip()
                elif pd.notna(nombre_producto) and str(nombre_producto).strip():
                    row['Title'] = str(nombre_producto).strip()
                else:
                    # Fallback
                    clase = variant_row.get('Clase', '')
                    if pd.notna(clase) and str(clase).strip():
                        row['Title'] = f"{clase} {category} - {modelo_hanson}"
                    else:
                        row['Title'] = f"Producto {category} - {modelo_hanson}"
            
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
            
            body_html += f"<p><strong>Modelo:</strong> {modelo_hanson}</p>"
            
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
                row['Image Position'] = str(image_position) if image_position else '1'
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
        
        # Información de variante (siempre se llena)
        row['Option1 Name'] = 'Talla' if is_first_variant else ''
        talla = variant_row.get('Talla', 'Única')
        row['Option1 Value'] = talla if pd.notna(talla) else 'Única'
        
        # Color como Option2 si existe
        color = variant_row.get('Color', '')
        if pd.notna(color) and str(color).strip():
            row['Option2 Name'] = 'Color' if is_first_variant else ''
            row['Option2 Value'] = str(color).strip()
        
        # SKU - Evitar notación científica
        sku_hanson = variant_row.get('SKU_Hanson', '')
        sku_palacio = variant_row.get('SKU_Palacio', '')
        
        # Formatear SKU para evitar notación científica
        if pd.notna(sku_hanson):
            try:
                # Si es un número, formatearlo sin decimales
                sku_val = float(sku_hanson)
                row['Variant SKU'] = str(int(sku_val))
                row['Variant Barcode'] = str(int(sku_val))
            except:
                row['Variant SKU'] = str(sku_hanson)
                row['Variant Barcode'] = str(sku_hanson)
        elif pd.notna(sku_palacio):
            try:
                sku_val = float(sku_palacio)
                row['Variant SKU'] = str(int(sku_val))
            except:
                row['Variant SKU'] = str(sku_palacio)
        else:
            row['Variant SKU'] = ''
            row['Variant Barcode'] = ''
        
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
        
        # Inventario
        stock = variant_row.get('Stock', 0)
        try:
            stock_num = int(float(stock)) if pd.notna(stock) else 0
        except:
            stock_num = 0
        
        row['Variant Inventory Qty'] = stock_num
        row['Variant Inventory Policy'] = 'deny'
        row['Variant Inventory Tracker'] = 'shopify' if self.track_inventory.get() else ''
        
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
        price_str = price_str.replace('$', '').replace(',', '').replace(' ', '')
        
        try:
            price_float = float(price_str)
            return f"{price_float:.2f}"
        except:
            return "0"
    
    def sanitize_handle(self, text):
        """Crear handle válido para Shopify"""
        handle = text.lower()
        handle = re.sub(r'[^a-z0-9\-_]+', '-', handle)
        handle = re.sub(r'-+', '-', handle)
        handle = handle.strip('-')
        return handle
    
    def generate_report(self, df, filename, total_products, total_images):
        """Generar reporte detallado"""
        try:
            report_path = os.path.join(self.output_dir, f"reporte_{filename.replace('.csv', '.txt')}")
            
            with open(report_path, 'w', encoding='utf-8') as f:
                f.write("REPORTE DE GENERACIÓN CSV SHOPIFY\n")
                f.write("=" * 60 + "\n\n")
                f.write(f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"Archivo generado: {filename}\n\n")
                
                # Resumen por categoría
                for cat in ['MUJER', 'HOMBRE', 'ACCESORIOS']:
                    cat_products = df[df['Product Category'] == cat]['Handle'].nunique()
                    if cat_products > 0:
                        f.write(f"{cat}: {cat_products} productos\n")
                
                f.write(f"\nTotal productos: {total_products}\n")
                f.write(f"Total imágenes: {total_images}\n")
                f.write(f"Total filas CSV: {len(df)}\n")
            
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
        
        for name, df in [('MUJER', self.df_mujer), 
                        ('HOMBRE', self.df_hombre), 
                        ('ACCESORIOS', self.df_accesorios)]:
            if df is not None and not df.empty:
                df_valid = df[df['Modelo_Hanson'].notna()]
                unique = df_valid['Modelo_Hanson'].nunique()
                variants = len(df_valid)
                
                summary += f"{name}:\n"
                summary += f"  • Productos únicos: {unique}\n"
                summary += f"  • Variantes: {variants}\n"
                
                # Verificar títulos según categoría
                if name == 'HOMBRE':
                    if 'Nombre_Producto' in df_valid.columns:
                        titles_ok = df_valid['Nombre_Producto'].notna().sum()
                        summary += f"  • Productos con título: {titles_ok}/{variants}\n"
                else:
                    titles_ok = 0
                    if 'Nombre_PH' in df_valid.columns:
                        titles_ok += df_valid['Nombre_PH'].notna().sum()
                    if 'Nombre_Hanson' in df_valid.columns:
                        titles_ok = max(titles_ok, df_valid['Nombre_Hanson'].notna().sum())
                    summary += f"  • Productos con título: {titles_ok}/{variants}\n"
                
                summary += "\n"
        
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
                
                # Verificar SKU_Hanson
                if 'SKU_Hanson' not in df_valid.columns:
                    issues.append(f"❌ {name}: Sin columna SKU_Hanson")
                else:
                    empty_skus = df_valid['SKU_Hanson'].isna().sum()
                    if empty_skus > 0:
                        warnings.append(f"⚠️ {name}: {empty_skus} variantes sin SKU_Hanson")
                
                # Verificar títulos según categoría
                if name == 'HOMBRE':
                    if 'Nombre_Producto' not in df_valid.columns:
                        issues.append(f"❌ {name}: Sin columna de nombre de producto")
                    else:
                        empty_names = df_valid['Nombre_Producto'].isna().sum()
                        if empty_names > 0:
                            warnings.append(f"⚠️ {name}: {empty_names} productos sin título")
                else:
                    has_name = False
                    if 'Nombre_PH' in df_valid.columns or 'Nombre_Hanson' in df_valid.columns:
                        has_name = True
                    if not has_name:
                        issues.append(f"❌ {name}: Sin columna de nombre")
        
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
            messagebox.showinfo("Validación", 
                               "✅ Todos los datos están correctos\n"
                               "✅ Columnas mapeadas correctamente\n"
                               "✅ Productos de HOMBRE con títulos correctos")
            self.log("✅ Validación exitosa", "SUCCESS")
    
    def preview_data(self):
        """Vista previa de datos"""
        if not self.df_mujer:
            messagebox.showinfo("Info", "Primero carga un archivo Excel")
            return
        
        preview_window = tk.Toplevel(self.root)
        preview_window.title("Vista Previa de Datos")
        preview_window.geometry("1400x600")
        
        notebook = ttk.Notebook(preview_window)
        notebook.pack(fill='both', expand=True, padx=5, pady=5)
        
        for name, df in [('MUJER', self.df_mujer), 
                        ('HOMBRE', self.df_hombre), 
                        ('ACCESORIOS', self.df_accesorios)]:
            if df is not None and not df.empty:
                frame = ttk.Frame(notebook)
                notebook.add(frame, text=name)
                
                tree_frame = ttk.Frame(frame)
                tree_frame.pack(fill='both', expand=True)
                
                # Columnas a mostrar
                if name == 'HOMBRE':
                    columns = ['Modelo_Hanson', 'SKU_Hanson', 'Nombre_Producto', 'Talla', 'Stock', 'Precio']
                else:
                    columns = ['Modelo_Hanson', 'SKU_Hanson', 'Nombre_PH', 'Talla', 'Stock', 'Precio']
                
                # Filtrar columnas que existan
                columns = [col for col in columns if col in df.columns]
                
                tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=20)
                
                for col in columns:
                    tree.heading(col, text=col.replace('_', ' '))
                    tree.column(col, width=150)
                
                # Scrollbars
                vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
                hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=tree.xview)
                tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
                
                # Llenar datos
                df_preview = df.head(100)
                for idx, row in df_preview.iterrows():
                    values = []
                    for col in columns:
                        val = row.get(col, '')
                        if pd.notna(val):
                            # Evitar notación científica en SKUs
                            if 'SKU' in col:
                                try:
                                    val_num = float(val)
                                    values.append(str(int(val_num)))
                                except:
                                    values.append(str(val)[:50])
                            else:
                                values.append(str(val)[:50])
                        else:
                            values.append('')
                    tree.insert('', 'end', values=values)
                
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