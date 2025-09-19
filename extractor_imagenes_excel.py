import pandas as pd
import os
import shutil
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import zipfile
from PIL import Image
import re

class PalacioShopifyImageExtractor:
    def __init__(self, root):
        self.root = root
        self.root.title("Palacio FW25 - Extractor con Modelo Hanson")
        self.root.geometry("950x700")
        
        self.excel_file = None
        self.output_dir = None
        self.all_products = []  # Lista ordenada de todos los productos
        
        self.create_widgets()
        
    def create_widgets(self):
        # Frame principal
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill='both', expand=True)
        
        # Título
        ttk.Label(main_frame, text="EXTRACTOR DE IMÁGENES - NOMENCLATURA POR MODELO HANSON", 
                 font=('Arial', 14, 'bold')).pack(pady=10)
        
        description = """
        Este programa extrae las imágenes en el orden exacto del Excel
        y las nombra usando el MODELO HANSON de cada producto.
        """
        ttk.Label(main_frame, text=description, wraplength=700, 
                 font=('Arial', 10)).pack(pady=5)
        
        # Frame de archivo
        file_frame = ttk.LabelFrame(main_frame, text="1. Archivo Excel", padding="10")
        file_frame.pack(fill='x', pady=10)
        
        self.file_label = ttk.Label(file_frame, text="No se ha seleccionado archivo", 
                                   relief=tk.SUNKEN, width=60)
        self.file_label.pack(side='left', padx=5)
        
        ttk.Button(file_frame, text="📁 Seleccionar Excel", 
                  command=self.load_excel_file).pack(side='left', padx=5)
        
        ttk.Button(file_frame, text="📊 Ver Orden de Productos", 
                  command=self.show_product_order).pack(side='left', padx=5)
        
        # Frame de salida
        output_frame = ttk.LabelFrame(main_frame, text="2. Carpeta de Salida", padding="10")
        output_frame.pack(fill='x', pady=10)
        
        self.output_label = ttk.Label(output_frame, text="No se ha seleccionado carpeta", 
                                     relief=tk.SUNKEN, width=60)
        self.output_label.pack(side='left', padx=5)
        
        ttk.Button(output_frame, text="📂 Seleccionar Carpeta", 
                  command=self.select_output_dir).pack(side='left', padx=5)
        
        # Opciones
        options_frame = ttk.LabelFrame(main_frame, text="3. Opciones de Nomenclatura", padding="10")
        options_frame.pack(fill='x', pady=10)
        
        ttk.Label(options_frame, text="Formato del nombre de archivo:", 
                 font=('Arial', 10, 'bold')).pack(anchor='w')
        
        self.naming_format = tk.StringVar(value="modelo_nombre")
        
        ttk.Radiobutton(options_frame, text="[Modelo Hanson]_[Nombre].jpg", 
                       variable=self.naming_format, 
                       value="modelo_nombre").pack(anchor='w', padx=20)
        
        ttk.Radiobutton(options_frame, text="[Modelo Hanson]_[SKU].jpg", 
                       variable=self.naming_format, 
                       value="modelo_sku").pack(anchor='w', padx=20)
        
        ttk.Radiobutton(options_frame, text="[Modelo Hanson]_[#].jpg (solo numeración)", 
                       variable=self.naming_format, 
                       value="modelo_numero").pack(anchor='w', padx=20)
        
        # Opciones adicionales
        self.organize_by_category = tk.BooleanVar(value=True)
        ttk.Checkbutton(options_frame, text="Organizar en carpetas por categoría", 
                       variable=self.organize_by_category).pack(anchor='w', pady=5)
        
        self.group_variants = tk.BooleanVar(value=False)
        ttk.Checkbutton(options_frame, text="Agrupar variantes del mismo modelo en subcarpetas", 
                       variable=self.group_variants).pack(anchor='w')
        
        self.create_mapping = tk.BooleanVar(value=True)
        ttk.Checkbutton(options_frame, text="Crear archivo de mapeo imagen-producto", 
                       variable=self.create_mapping).pack(anchor='w')
        
        # Botones de acción
        action_frame = ttk.Frame(main_frame)
        action_frame.pack(pady=15)
        
        self.extract_btn = ttk.Button(action_frame, 
                                     text="🚀 EXTRAER CON MODELO HANSON", 
                                     command=self.extract_images_with_model,
                                     style='Accent.TButton')
        self.extract_btn.pack(side='left', padx=5)
        
        ttk.Button(action_frame, text="🔍 Analizar Estructura", 
                  command=self.analyze_structure).pack(side='left', padx=5)
        
        # Progress bar
        self.progress = ttk.Progressbar(main_frame, mode='determinate')
        self.progress.pack(fill='x', pady=5)
        
        # Status label
        self.status_label = ttk.Label(main_frame, text="Listo para procesar", 
                                     font=('Arial', 9))
        self.status_label.pack()
        
        # Log
        log_frame = ttk.LabelFrame(main_frame, text="Log de Proceso", padding="5")
        log_frame.pack(fill='both', expand=True, pady=10)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=10)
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
    
    def load_excel_file(self):
        """Cargar archivo Excel y mantener el orden de productos"""
        filename = filedialog.askopenfilename(
            title="Seleccionar archivo Excel",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")]
        )
        
        if filename:
            self.excel_file = filename
            self.file_label.config(text=os.path.basename(filename))
            self.log(f"Archivo cargado: {os.path.basename(filename)}", "SUCCESS")
            
            # Cargar productos en orden
            self.load_products_in_order()
    
    def load_products_in_order(self):
        """Cargar productos manteniendo el orden exacto del Excel"""
        try:
            self.update_status("Cargando productos en orden...")
            self.all_products = []
            
            # Orden de procesamiento de hojas
            sheet_order = ['MUJER', 'HOMBRE', 'ACCESORIOS']
            
            for sheet_name in sheet_order:
                try:
                    # Leer con headers en fila 2
                    df = pd.read_excel(self.excel_file, sheet_name=sheet_name, header=2)
                    
                    # Limpiar nombres de columnas
                    df.columns = df.columns.str.strip()
                    
                    # Renombrar columnas problemáticas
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
                        'Tallaje\r\nPalacio': 'Talla',
                        'Tallaje\nPalacio': 'Talla'
                    }
                    df.rename(columns=column_mapping, inplace=True)
                    
                    # Procesar cada fila EN ORDEN
                    for idx, row in df.iterrows():
                        modelo = row.get('Modelo_Hanson', '')
                        
                        # Solo procesar filas con modelo válido
                        if pd.notna(modelo) and str(modelo).strip() != '':
                            product_info = {
                                'sheet': sheet_name,
                                'row_index': idx,
                                'modelo': str(modelo).strip(),
                                'sku_palacio': row.get('SKU_Palacio', ''),
                                'sku_hanson': row.get('SKU_Hanson', ''),
                                'nombre_ph': row.get('Nombre_PH', ''),
                                'nombre_hanson': row.get('Nombre_Hanson', ''),
                                'talla': row.get('Talla', ''),
                                'color': row.get('Color', ''),
                                'precio': row.get('Precio', '')
                            }
                            self.all_products.append(product_info)
                    
                    self.log(f"{sheet_name}: {len(df)} filas procesadas")
                    
                except Exception as e:
                    self.log(f"Error cargando {sheet_name}: {str(e)}", "WARNING")
            
            self.log(f"Total de productos con imagen: {len(self.all_products)}", "SUCCESS")
            self.update_status(f"Cargados {len(self.all_products)} productos")
            
        except Exception as e:
            self.log(f"Error cargando productos: {str(e)}", "ERROR")
    
    def select_output_dir(self):
        """Seleccionar directorio de salida"""
        directory = filedialog.askdirectory(title="Seleccionar carpeta de salida")
        if directory:
            self.output_dir = directory
            self.output_label.config(text=directory)
            self.log(f"Carpeta de salida: {directory}", "SUCCESS")
    
    def analyze_structure(self):
        """Analizar estructura y contar imágenes"""
        if not self.excel_file:
            messagebox.showwarning("Advertencia", "Primero selecciona un archivo Excel")
            return
        
        try:
            # Contar imágenes
            with zipfile.ZipFile(self.excel_file, 'r') as zip_file:
                image_files = [f for f in zip_file.namelist() if f.startswith('xl/media/')]
                image_count = len(image_files)
            
            # Contar productos únicos por modelo
            unique_models = set()
            for product in self.all_products:
                unique_models.add(product['modelo'])
            
            summary = f"""
ANÁLISIS DEL ARCHIVO
{'='*40}

📁 Archivo: {os.path.basename(self.excel_file)}
🖼️ Total de imágenes en el Excel: {image_count}
📦 Total de productos (filas): {len(self.all_products)}
🏷️ Modelos únicos: {len(unique_models)}

DISTRIBUCIÓN:
"""
            # Contar por categoría
            for sheet in ['MUJER', 'HOMBRE', 'ACCESORIOS']:
                count = sum(1 for p in self.all_products if p['sheet'] == sheet)
                summary += f"  • {sheet}: {count} productos\n"
            
            summary += f"""
NOTA: Las imágenes se asignarán en el orden
en que aparecen los productos en el Excel.
Primera imagen → Primer producto
Segunda imagen → Segundo producto, etc.
"""
            
            self.log(summary)
            messagebox.showinfo("Análisis", summary)
            
        except Exception as e:
            self.log(f"Error en análisis: {str(e)}", "ERROR")
    
    def extract_images_with_model(self):
        """Extraer y nombrar imágenes con Modelo Hanson"""
        if not self.excel_file or not self.output_dir:
            messagebox.showwarning("Advertencia", "Selecciona archivo Excel y carpeta de salida")
            return
        
        if not self.all_products:
            messagebox.showwarning("Advertencia", "No se encontraron productos en el Excel")
            return
        
        try:
            self.extract_btn.config(state='disabled')
            self.progress['value'] = 0
            
            # Crear carpeta principal
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            main_folder = os.path.join(self.output_dir, f"Imagenes_Modelo_Hanson_{timestamp}")
            os.makedirs(main_folder, exist_ok=True)
            
            self.log("="*60)
            self.log("EXTRACCIÓN CON NOMENCLATURA MODELO HANSON")
            self.log("="*60)
            
            # Extraer todas las imágenes
            extracted_images = self.extract_all_images_in_order()
            
            if extracted_images:
                # Asociar cada imagen con su producto correspondiente
                self.assign_images_to_products(main_folder, extracted_images)
                
                # Generar archivos de reporte
                self.generate_mapping_file(main_folder)
                self.generate_report(main_folder, len(extracted_images))
                
                self.log(f"✅ PROCESO COMPLETADO", "SUCCESS")
                self.log(f"✅ {len(extracted_images)} imágenes procesadas", "SUCCESS")
                
                # Abrir carpeta
                if messagebox.askyesno("Proceso Completado", 
                                      f"Se procesaron {len(extracted_images)} imágenes.\n"
                                      f"Se nombraron con el Modelo Hanson de cada producto.\n\n"
                                      f"¿Deseas abrir la carpeta de salida?"):
                    if os.name == 'nt':
                        os.startfile(main_folder)
            else:
                self.log("No se encontraron imágenes en el archivo", "WARNING")
            
        except Exception as e:
            self.log(f"Error: {str(e)}", "ERROR")
            messagebox.showerror("Error", str(e))
        finally:
            self.extract_btn.config(state='normal')
            self.progress['value'] = 0
    
    def extract_all_images_in_order(self):
        """Extraer todas las imágenes manteniendo el orden"""
        self.update_status("Extrayendo imágenes del archivo Excel...")
        extracted_images = []
        
        try:
            with zipfile.ZipFile(self.excel_file, 'r') as zip_file:
                # Buscar imágenes en xl/media/
                image_files = sorted([f for f in zip_file.namelist() 
                                    if f.startswith('xl/media/')])
                
                if not image_files:
                    # Buscar en otras ubicaciones
                    image_files = sorted([f for f in zip_file.namelist() 
                                        if '/media/' in f or 
                                        f.endswith(('.png', '.jpg', '.jpeg', '.gif'))])
                
                total_images = len(image_files)
                self.log(f"Encontradas {total_images} imágenes para extraer")
                
                for idx, image_file in enumerate(image_files):
                    try:
                        # Actualizar progreso
                        self.progress['value'] = (idx / total_images) * 50
                        self.update_status(f"Extrayendo imagen {idx + 1}/{total_images}")
                        
                        # Extraer datos de imagen
                        image_data = zip_file.read(image_file)
                        
                        # Obtener extensión
                        _, ext = os.path.splitext(image_file)
                        if not ext:
                            ext = '.jpg'
                        
                        extracted_images.append({
                            'index': idx,
                            'data': image_data,
                            'extension': ext,
                            'original_path': image_file
                        })
                        
                    except Exception as e:
                        self.log(f"Error extrayendo {image_file}: {str(e)}", "WARNING")
                
        except Exception as e:
            self.log(f"Error durante extracción: {str(e)}", "ERROR")
        
        return extracted_images
    
    def assign_images_to_products(self, main_folder, extracted_images):
        """Asignar cada imagen a su producto correspondiente por orden"""
        self.update_status("Asignando imágenes a productos...")
        
        # Crear estructura de carpetas
        if self.organize_by_category.get():
            folders = {}
            for cat in ['MUJER', 'HOMBRE', 'ACCESORIOS']:
                folders[cat] = os.path.join(main_folder, cat)
                os.makedirs(folders[cat], exist_ok=True)
        else:
            folders = {cat: main_folder for cat in ['MUJER', 'HOMBRE', 'ACCESORIOS']}
        
        # Mapeo de imágenes procesadas
        mapping_data = []
        
        # Procesar imagen por imagen en orden
        total_to_process = min(len(extracted_images), len(self.all_products))
        self.log(f"Asociando {total_to_process} imágenes con productos...")
        
        # Contador de imágenes por modelo (para manejar duplicados)
        model_counters = {}
        
        for i in range(total_to_process):
            image = extracted_images[i]
            product = self.all_products[i]
            
            # Actualizar progreso
            self.progress['value'] = 50 + (i / total_to_process) * 50
            self.update_status(f"Procesando imagen {i + 1}/{total_to_process}")
            
            # Obtener modelo y limpiar
            modelo = self.sanitize_filename(product['modelo'])
            
            # Contar si hay múltiples imágenes del mismo modelo
            if modelo in model_counters:
                model_counters[modelo] += 1
                counter = model_counters[modelo]
            else:
                model_counters[modelo] = 1
                counter = 1
            
            # Generar nombre según formato seleccionado
            if self.naming_format.get() == "modelo_nombre":
                nombre = product.get('nombre_ph') or product.get('nombre_hanson') or ''
                nombre = self.sanitize_filename(str(nombre))
                if nombre and nombre != 'nan':
                    if counter > 1:
                        filename = f"{modelo}_{nombre}_{counter}{image['extension']}"
                    else:
                        filename = f"{modelo}_{nombre}{image['extension']}"
                else:
                    if counter > 1:
                        filename = f"{modelo}_{counter}{image['extension']}"
                    else:
                        filename = f"{modelo}{image['extension']}"
                        
            elif self.naming_format.get() == "modelo_sku":
                sku = product.get('sku_palacio') or product.get('sku_hanson') or ''
                sku = str(sku).strip()
                if sku and sku != 'nan':
                    filename = f"{modelo}_{sku}{image['extension']}"
                else:
                    if counter > 1:
                        filename = f"{modelo}_{counter}{image['extension']}"
                    else:
                        filename = f"{modelo}{image['extension']}"
                        
            else:  # modelo_numero
                if counter > 1:
                    filename = f"{modelo}_{counter}{image['extension']}"
                else:
                    filename = f"{modelo}{image['extension']}"
            
            # Crear subcarpeta si está habilitado agrupar variantes
            if self.group_variants.get():
                model_folder = os.path.join(folders[product['sheet']], modelo)
                os.makedirs(model_folder, exist_ok=True)
                final_path = os.path.join(model_folder, filename)
            else:
                final_path = os.path.join(folders[product['sheet']], filename)
            
            # Guardar imagen
            with open(final_path, 'wb') as f:
                f.write(image['data'])
            
            # Registrar en mapeo
            mapping_data.append({
                'imagen': filename,
                'categoria': product['sheet'],
                'modelo': product['modelo'],
                'sku_palacio': product.get('sku_palacio', ''),
                'nombre_ph': product.get('nombre_ph', ''),
                'talla': product.get('talla', ''),
                'precio': product.get('precio', '')
            })
            
            self.log(f"  ✓ Imagen {i+1}: {filename}", "SUCCESS")
        
        # Guardar mapeo si está habilitado
        if self.create_mapping.get() and mapping_data:
            mapping_df = pd.DataFrame(mapping_data)
            mapping_path = os.path.join(main_folder, "MAPEO_IMAGENES_PRODUCTOS.xlsx")
            mapping_df.to_excel(mapping_path, index=False)
            self.log(f"✓ Archivo de mapeo creado: MAPEO_IMAGENES_PRODUCTOS.xlsx", "SUCCESS")
        
        # Procesar imágenes sobrantes
        if len(extracted_images) > len(self.all_products):
            extras_folder = os.path.join(main_folder, "_IMAGENES_EXTRAS")
            os.makedirs(extras_folder, exist_ok=True)
            
            for i in range(len(self.all_products), len(extracted_images)):
                image = extracted_images[i]
                extra_name = f"imagen_extra_{i+1:04d}{image['extension']}"
                extra_path = os.path.join(extras_folder, extra_name)
                
                with open(extra_path, 'wb') as f:
                    f.write(image['data'])
            
            self.log(f"⚠ {len(extracted_images) - len(self.all_products)} imágenes extras guardadas en _IMAGENES_EXTRAS", "WARNING")
        
        self.update_status("Proceso completado")
    
    def sanitize_filename(self, filename):
        """Limpiar nombre para ser válido como archivo"""
        # Convertir a string y limpiar
        filename = str(filename).strip()
        
        # Eliminar caracteres problemáticos
        filename = re.sub(r'[<>:"/\\|?*\r\n\t]', '_', filename)
        
        # Reemplazar múltiples espacios/guiones bajos
        filename = re.sub(r'_+', '_', filename)
        filename = re.sub(r'\s+', ' ', filename)
        
        # Eliminar puntos al final (excepto la extensión)
        filename = filename.rstrip('.')
        
        # Limitar longitud
        if len(filename) > 100:
            filename = filename[:100]
        
        return filename.strip('_').strip()
    
    def generate_mapping_file(self, main_folder):
        """Generar archivo de mapeo detallado"""
        try:
            # Crear lista completa de productos con sus imágenes asignadas
            mapping_data = []
            
            for i, product in enumerate(self.all_products):
                mapping_data.append({
                    'Orden': i + 1,
                    'Categoría': product['sheet'],
                    'Modelo_Hanson': product['modelo'],
                    'SKU_Palacio': product.get('sku_palacio', ''),
                    'SKU_Hanson': product.get('sku_hanson', ''),
                    'Nombre_PH': product.get('nombre_ph', ''),
                    'Nombre_Hanson': product.get('nombre_hanson', ''),
                    'Talla': product.get('talla', ''),
                    'Color': product.get('color', ''),
                    'Precio': product.get('precio', ''),
                    'Imagen_Asignada': f"Imagen_{i+1}"
                })
            
            if mapping_data:
                df = pd.DataFrame(mapping_data)
                excel_path = os.path.join(main_folder, "LISTA_COMPLETA_PRODUCTOS.xlsx")
                df.to_excel(excel_path, index=False)
                self.log(f"✓ Lista completa generada: LISTA_COMPLETA_PRODUCTOS.xlsx", "SUCCESS")
                
        except Exception as e:
            self.log(f"Error generando mapeo: {str(e)}", "WARNING")
    
    def generate_report(self, main_folder, total_images):
        """Generar reporte final"""
        try:
            report_path = os.path.join(main_folder, "REPORTE_EXTRACCION.txt")
            
            with open(report_path, 'w', encoding='utf-8') as f:
                f.write("REPORTE DE EXTRACCIÓN CON MODELO HANSON\n")
                f.write("=" * 60 + "\n\n")
                f.write(f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"Archivo: {os.path.basename(self.excel_file)}\n\n")
                
                f.write("RESUMEN:\n")
                f.write("-" * 30 + "\n")
                f.write(f"• Total de imágenes extraídas: {total_images}\n")
                f.write(f"• Total de productos: {len(self.all_products)}\n")
                f.write(f"• Imágenes asignadas: {min(total_images, len(self.all_products))}\n\n")
                
                f.write("NOMENCLATURA UTILIZADA:\n")
                f.write("-" * 30 + "\n")
                f.write("• Todas las imágenes se nombraron con el MODELO HANSON\n")
                f.write("• Formato: [Modelo_Hanson]_[identificador].jpg\n\n")
                
                f.write("ESTRUCTURA DE CARPETAS:\n")
                f.write("-" * 30 + "\n")
                if self.organize_by_category.get():
                    f.write("📁 MUJER/\n")
                    f.write("   └── [Imágenes con Modelo Hanson]\n")
                    f.write("📁 HOMBRE/\n")
                    f.write("   └── [Imágenes con Modelo Hanson]\n")
                    f.write("📁 ACCESORIOS/\n")
                    f.write("   └── [Imágenes con Modelo Hanson]\n\n")
                
                f.write("ARCHIVOS GENERADOS:\n")
                f.write("-" * 30 + "\n")
                f.write("• MAPEO_IMAGENES_PRODUCTOS.xlsx - Mapeo detallado\n")
                f.write("• LISTA_COMPLETA_PRODUCTOS.xlsx - Lista de todos los productos\n\n")
                
                f.write("SIGUIENTE PASO:\n")
                f.write("-" * 30 + "\n")
                f.write("1. Verifica que las imágenes correspondan a sus modelos\n")
                f.write("2. Sube las imágenes a Shopify Admin > Archivos\n")
                f.write("3. Copia las URLs generadas por Shopify\n")
                f.write("4. Actualiza el Excel original con los links\n")
            
            self.log(f"✓ Reporte generado: REPORTE_EXTRACCION.txt", "SUCCESS")
            
        except Exception as e:
            self.log(f"Error generando reporte: {str(e)}", "WARNING")
    
    def show_product_order(self):
        """Mostrar el orden de productos como aparecen en el Excel"""
        if not self.all_products:
            messagebox.showinfo("Info", "Primero carga un archivo Excel")
            return
        
        # Crear ventana
        order_window = tk.Toplevel(self.root)
        order_window.title("Orden de Productos en Excel")
        order_window.geometry("900x600")
        
        # Frame con scrollbar
        frame = ttk.Frame(order_window)
        frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Treeview
        columns = ('Categoría', 'Modelo', 'SKU', 'Nombre', 'Talla')
        tree = ttk.Treeview(frame, columns=columns, show='tree headings', height=20)
        
        tree.heading('#0', text='#')
        tree.heading('Categoría', text='Categoría')
        tree.heading('Modelo', text='Modelo Hanson')
        tree.heading('SKU', text='SKU Palacio')
        tree.heading('Nombre', text='Nombre PH')
        tree.heading('Talla', text='Talla')
        
        # Configurar anchos
        tree.column('#0', width=50)
        tree.column('Categoría', width=100)
        tree.column('Modelo', width=150)
        tree.column('SKU', width=100)
        tree.column('Nombre', width=300)
        tree.column('Talla', width=80)
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(frame, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        
        # Llenar con productos en orden
        for i, product in enumerate(self.all_products, 1):
            tree.insert('', 'end', 
                       text=str(i),
                       values=(
                           product['sheet'],
                           product['modelo'],
                           product.get('sku_palacio', ''),
                           product.get('nombre_ph', ''),
                           product.get('talla', '')
                       ))
        
        # Layout
        tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # Label informativo
        info_label = ttk.Label(order_window, 
                             text=f"Total: {len(self.all_products)} productos. "
                             f"Las imágenes se asignarán en este orden exacto.",
                             font=('Arial', 10, 'bold'))
        info_label.pack(pady=5)

def main():
    root = tk.Tk()
    app = PalacioShopifyImageExtractor(root)
    root.mainloop()

if __name__ == "__main__":
    main()