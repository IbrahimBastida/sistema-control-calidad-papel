### PROGRAMA PARA EL CONTROL DE LA CALIDAD DEL PAPEL ####

import pandas as pd
import numpy as np
import tkinter as tk 
import matplotlib
#matplotlib.use('TkAgg')   # Forzar backend Tkinter
import matplotlib.pyplot as plt
import seaborn as sns
import os
import sys
import locale
from datetime import datetime, date
from tkinter import messagebox,filedialog,ttk,scrolledtext
from PIL import Image, ImageTk

# Variables globales para respaldo
df_original = None
df=None
df_inicial=None

subdirectorio = os.path.dirname(os.path.abspath(__file__)) # Obtener subdirectorio donde está corriendo el fichero .py
os.chdir(subdirectorio) # Cambiar de subdirectorio 

def resource_path(relative_path):
    """Obtiene la ruta absoluta a un recurso, compatible con PyInstaller."""
    try:
        # PyInstaller crea una carpeta temporal y guarda los recursos en _MEIPASS
        base_path = sys._MEIPASS
    except AttributeError:
        # En modo desarrollo, __file__ es la ruta del script
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)

# ------------------------------------------------------------
# CARGA DE DATOS
# ------------------------------------------------------------
def seleccionar_archivo():
        global df,df_inicial
        # 1. Abrir el diálogo y esperar la elección del usuario
        archivo = filedialog.askopenfilename(
            title="Selecciona el archivo a cargar",
            filetypes=[("Archivos de Excell", "*.xl*"), ("Todos los archivos", "*.*")]
        )
        archivo = archivo.replace(" .py", ".py")
        if not archivo:  # Usuario canceló
            return
                
        directorio = os.path.dirname(archivo)
        # Cargar los datos de excell
        ruta=directorio
        #os.chdir(ruta)
        try:
            df = pd.read_excel(archivo, sheet_name='Base Datos',
                        engine='openpyxl',          # para ficheros .xlsm
                        skiprows=3,                 #(salta las 3 primeras filas)
                        usecols=['Fecha','Día',     #Columnas a importar
                                'Turno','Hora',
                                'Surtido','Medida',
                                'Lote','Bobina',
                                'Peso','Clasificación',
                                'Defecto'])  
            
            ##1-Preparación y limpieza inicial 
            df=df.dropna(subset=["Surtido"])  # eliminar filas que tengan valores faltantes (NaN) solo en la columna llamada "Surtido".
            df['Lote'] = pd.to_numeric(df['Lote'], errors='coerce').astype('Int64') # Convertir Lote a numérico (errores -> NaN) y luego a Int64
            df["Es_No_Conforme"] = (df["Clasificación"] == "No Conformes").astype(int) # Convertir Clasificación a variable binaria
            df['Fecha'] = pd.to_datetime(df['Fecha'])
            dias_semana = {0: 'lunes', 1: 'martes', 2: 'miércoles', 3: 'jueves',
                       4: 'viernes', 5: 'sábado', 6: 'domingo'}
            df['Día'] = df['Fecha'].dt.weekday.map(dias_semana) # Convertir dia a dia de la semana
            df_inicial=df.copy() #Gardar el df inicial leido
            
            tree = ttk.Treeview(Ventana, columns=list(df.columns), show="headings") # Mostrar en la pantalla principal los datos importados
            vsb = ttk.Scrollbar(Ventana, orient="vertical", command=tree.yview)
            tree.configure(yscrollcommand=vsb.set)

            for col in df.columns:
                tree.heading(col, text=col)
                tree.column(col, width=100)
            for _, row in df.iterrows():
                tree.insert("", tk.END, values=tuple(row))
                tree.place(x=1, y=10, width=1080, height=430)
                vsb.place(x=1070, y=10, height=430, width=20) 
        
        #Validación de Errores al importar        
        except FileNotFoundError:
            lbl = tk.Label(Ventana, text="❌ Error: Archivo no encontrado", fg="red")
            lbl.place(x=350, y=50)
            lbl.bind("<Button-1>", lambda e: lbl.destroy())  # desaparece al hacer clic
        except ValueError as e:
            lbl = tk.Label(Ventana, text=f"❌ Error en formato o datos: {e}", fg="red")
            lbl.place(x=350, y=50)
        except Exception as e:
            lbl = tk.Label(Ventana, text=f"❌ Error inesperado: {e}", fg="red")
            lbl.place(x=350, y=50)

# ------------------------------------------------------------
# FILTROS
# ------------------------------------------------------------
def filtrar_por_período():
    global df, df_original
    
    df= df_inicial
    # Si es la primera vez, guardar copia original
    if df_original is None:
        df_original = df.copy()
    
    # Ventana de selección
    ventana_filtro = tk.Toplevel(Ventana)
    ventana_filtro.title("Filtrar por período")
    ventana_filtro.geometry("400x250+200+60")
    ventana_filtro.resizable(False, False)
    
    tk.Label(ventana_filtro, text="Fecha inicial (DD/MM/AAAA):", font=("Arial", 10)).pack(pady=5)
    entry_inicio = ttk.Entry(ventana_filtro, width=20, font=("Arial", 10))
    entry_inicio.pack(pady=5)
    entry_inicio.insert(0, df['Fecha'].min().strftime('%d/%m/%Y'))
    
    tk.Label(ventana_filtro, text="Fecha final (DD/MM/AAAA):", font=("Arial", 10)).pack(pady=5)
    entry_fin = ttk.Entry(ventana_filtro, width=20, font=("Arial", 10))
    entry_fin.pack(pady=5)
    entry_fin.insert(0, df['Fecha'].max().strftime('%d/%m/%Y'))
    
    # Función para aplicar el filtro 
    def aplicar_filtro():
        global df
        try:
            fecha_ini = datetime.strptime(entry_inicio.get(), '%d/%m/%Y') 
            fecha_fin = datetime.strptime(entry_fin.get(), '%d/%m/%Y')
            # Asegurar que la columna Fecha sea datetime
            if not pd.api.types.is_datetime64_any_dtype(df['Fecha']):
                df['Fecha'] = pd.to_datetime(df['Fecha'])
            # Aplicar filtro 
            mascara = (df['Fecha'] >= fecha_ini) & (df['Fecha'] <= fecha_fin)
            df_filtrado = df[mascara].copy()
            
            if df_filtrado.empty:
                messagebox.showwarning("Sin datos", "No hay registros en el rango seleccionado.")
                return
            
            # Actualizar variable global
            df = df_filtrado
            messagebox.showinfo("Filtro aplicado", f"Se han seleccionado {len(df)} filas.\nPeríodo: {fecha_ini.strftime('%d/%m/%Y')} a {fecha_fin.strftime('%d/%m/%Y')}")
            ventana_filtro.destroy()
            
            tree = ttk.Treeview(Ventana, columns=list(df.columns), show="headings") # Mostrar en la pantalla principal los datos importados
            vsb = ttk.Scrollbar(Ventana, orient="vertical", command=tree.yview)
            tree.configure(yscrollcommand=vsb.set)

            for col in df.columns:
                tree.heading(col, text=col)
                tree.column(col, width=100)
            for _, row in df.iterrows():
                tree.insert("", tk.END, values=tuple(row))
                tree.place(x=1, y=10, width=1080, height=430)
                vsb.place(x=1070, y=10, height=430, width=20) 
            
        except ValueError:
            messagebox.showerror("Error", "Formato de fecha inválido. Use DD/MM/AAAA")
    
    # Función para restaurar datos originales 
    def restaurar_original():
        global df, df_original
        if df_inicial is not None:
            df = df_inicial.copy()
            messagebox.showinfo("Restaurado", "Se han restaurados los Datos originales.")
            ventana_filtro.destroy()
            tree = ttk.Treeview(Ventana, columns=list(df.columns), show="headings") # Mostrar en la pantalla principal los datos importados
            vsb = ttk.Scrollbar(Ventana, orient="vertical", command=tree.yview)
            tree.configure(yscrollcommand=vsb.set)

            for col in df.columns:
                tree.heading(col, text=col)
                tree.column(col, width=100)
            for _, row in df.iterrows():
                tree.insert("", tk.END, values=tuple(row))
                tree.place(x=1, y=10, width=1080, height=430)
                vsb.place(x=1070, y=10, height=430, width=20) 
        else:
            messagebox.showinfo("Sin respaldo", "No hay datos originales para restaurar.")
    
    # Botones
    frame_botones = tk.Frame(ventana_filtro)
    frame_botones.pack(pady=20)
    
    btn_aplicar = tk.Button(frame_botones, text="Aplicar filtro", command=aplicar_filtro,
                            bg="lightgreen", font=("Arial", 10, "bold"), width=15)
    btn_aplicar.pack(side=tk.LEFT, padx=10)
    
    btn_restaurar = tk.Button(frame_botones, text="Restaurar original", command=restaurar_original,
                              bg="lightgreen", font=("Arial", 10, "bold"), width=15)
    btn_restaurar.pack(side=tk.LEFT, padx=10)    
    # Botón para cerrar esta ventana hija 
    btn_cerrar = tk.Button(ventana_filtro, 
                           text="Cerrar", 
                           command=ventana_filtro.destroy, #Cerrar la Venta Hija
                           bg="lightblue",           # fondo
                           fg="darkblue",            # texto
                           font=("Arial", 12, "bold"),
                           width=12,                 # ancho en caracteres
                           height=1,                 # alto en líneas de texto
                           bd=4,                     # borde grueso
                           relief="raised",          # borde en relieve
                           cursor="hand2",            # cursor mano
                           state="normal"           # Estado del boton (normal, active, disabled)
                           )
    btn_cerrar.place(width=10, height=30)
    btn_cerrar.pack()
    
def abrir_ventana_filtros():
    global df, df_original, df_inicial
    
    # Respaldo original si aún no existe    
    if df_inicial is None:
        df_inicial = df.copy()
    
    ventana_filtros = tk.Toplevel(Ventana)
    ventana_filtros.title("Filtros avanzados")
    ventana_filtros.geometry("700x500+200+40")
    
    # Lista para almacenar los filtros (cada filtro es un diccionario)
    filtros_activos = []
    
    # ---------- Widgets para definir un filtro ----------
    frame_nuevo = tk.LabelFrame(ventana_filtros, text="Nuevo filtro", padx=10, pady=10)
    frame_nuevo.pack(pady=10, padx=10, fill=tk.X)
    
    # Columna
    tk.Label(frame_nuevo, text="Columna:").grid(row=0, column=0, padx=5, pady=5, sticky='w')
    columna_var = tk.StringVar()
    columnas = list(df.columns)
    combo_col = ttk.Combobox(frame_nuevo, textvariable=columna_var, values=columnas, width=20, state="readonly")
    combo_col.grid(row=0, column=1, padx=5, pady=5)
    combo_col.current(0)
    
    # Operador
    tk.Label(frame_nuevo, text="Operador:").grid(row=0, column=2, padx=5, pady=5, sticky='w')
    operador_var = tk.StringVar()
    combo_op = ttk.Combobox(frame_nuevo, textvariable=operador_var, width=15, state="readonly")
    combo_op.grid(row=0, column=3, padx=5, pady=5)
    
    # Valor
    tk.Label(frame_nuevo, text="Valor:").grid(row=0, column=4, padx=5, pady=5, sticky='w')
    valor_entry = ttk.Entry(frame_nuevo, width=20)
    valor_entry.grid(row=0, column=5, padx=5, pady=5)
    
    # Actualizar operadores según el tipo de columna
    def actualizar_operadores(*args):
        col = columna_var.get()
        if col:
            tipo = df[col].dtype
            if pd.api.types.is_numeric_dtype(tipo):
                ops = ["==", "!=", ">", "<", ">=", "<="]
            elif pd.api.types.is_datetime64_any_dtype(tipo):
                ops = ["==", "!=", ">", "<", ">=", "<="]
            else:  # texto u objeto 
                ops = ["==", "!=", "contiene", "no contiene", "comienza con", "termina con"]
            combo_op['values'] = ops
            if ops:
                operador_var.set(ops[0])
    columna_var.trace('w', actualizar_operadores)
    actualizar_operadores()  # inicializar
    # Botón para añadir filtro
    def agregar_filtro():
        col = columna_var.get()
        op = operador_var.get()
        val = valor_entry.get()
        if not col or not op or not val:
            messagebox.showwarning("Campos incompletos", "Debe completar columna, operador y valor.")
            return
        # Validar tipo de valor según columna 
        tipo = df[col].dtype
        if pd.api.types.is_numeric_dtype(tipo):
            try:
                val = float(val) if '.' in val else int(val)
            except ValueError:
                messagebox.showerror("Valor inválido", f"Para la columna numérica '{col}' ingrese un número.")
                return
        elif pd.api.types.is_datetime64_any_dtype(tipo):
            try:
                val = pd.to_datetime(val, format='%d/%m/%Y')
            except:
                try:
                    val = pd.to_datetime(val)
                except:
                    messagebox.showerror("Valor inválido", f"Para fecha use formato DD/MM/AAAA (ej. 25/12/2024).")
                    return
        # Guardar filtro
        filtros_activos.append({'col': col, 'op': op, 'val': val})
        actualizar_lista_filtros()
        valor_entry.delete(0, tk.END)
       # messagebox.showinfo("Filtro añadido", f"Filtro: {col} {op} {val}")
    
    btn_agregar = tk.Button(frame_nuevo, text="➕ Añadir filtro", command=agregar_filtro, bg="lightgreen")
    btn_agregar.grid(row=1, column=0, columnspan=6, pady=10)
    
    # ---------- Lista de filtros activos ----------
    frame_lista = tk.LabelFrame(ventana_filtros, text="Filtros activos", padx=10, pady=10)
    frame_lista.pack(pady=10, padx=10, fill=tk.BOTH, expand=True)
    
    lista_filtros = tk.Listbox(frame_lista, height=6)
    lista_filtros.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    scroll_lista = tk.Scrollbar(frame_lista, orient=tk.VERTICAL, command=lista_filtros.yview)
    scroll_lista.pack(side=tk.RIGHT, fill=tk.Y)
    lista_filtros.config(yscrollcommand=scroll_lista.set)
    
    def actualizar_lista_filtros():
        lista_filtros.delete(0, tk.END)
        for i, f in enumerate(filtros_activos):
            texto = f"{f['col']} {f['op']} {f['val']}"
            lista_filtros.insert(tk.END, texto)
    
    def eliminar_filtro_seleccionado():
        seleccion = lista_filtros.curselection()
        if seleccion:
            idx = seleccion[0]
            filtros_activos.pop(idx)
            actualizar_lista_filtros()
            messagebox.showinfo("Filtro eliminado", "El filtro ha sido eliminado.")
        else:
            messagebox.showwarning("Selección", "Seleccione un filtro para eliminar.")
    
    def limpiar_todos_filtros():
        filtros_activos.clear()
        actualizar_lista_filtros()
        messagebox.showinfo("Filtros limpiados", "Se han eliminado todos los filtros.")
    
    frame_botones_filtros = tk.Frame(frame_lista)
    frame_botones_filtros.pack(side=tk.BOTTOM, pady=5)
    tk.Button(frame_botones_filtros, text="🗑 Eliminar seleccionado", command=eliminar_filtro_seleccionado).pack(side=tk.LEFT, padx=5)
    tk.Button(frame_botones_filtros, text="🧹 Limpiar todos", command=limpiar_todos_filtros).pack(side=tk.LEFT, padx=5)
    
    # ---------- Botones de aplicar y restaurar ----------
    frame_acciones = tk.Frame(ventana_filtros)
    frame_acciones.pack(pady=15)
    
    def aplicar_filtros():
        if not filtros_activos:
            messagebox.showinfo("Sin filtros", "No hay filtros para aplicar.")
            return
        # Comenzar desde el DataFrame original
        df_temp = df_inicial.copy()
        for f in filtros_activos:
            col = f['col']
            op = f['op']
            val = f['val']
            serie = df_temp[col]
            # Aplicar operador según tipo 
            
            #print() Escrib     
            #if 
            
            if op == "==":
                mascara = serie == val
            elif op == "!=":
                mascara = serie != val
            elif op == ">":
                mascara = serie > val
            elif op == "<":
                mascara = serie < val
            elif op == ">=":
                mascara = serie >= val
            elif op == "<=":
                mascara = serie <= val
            elif op == "contiene":
                mascara = serie.astype(str).str.contains(str(val), case=False, na=False)
            elif op == "no contiene":
                mascara = ~serie.astype(str).str.contains(str(val), case=False, na=False)
            elif op == "comienza con":
                mascara = serie.astype(str).str.startswith(str(val), na=False)
            elif op == "termina con":
                mascara = serie.astype(str).str.endswith(str(val), na=False)
            else:
                raise ValueError(f"Operador no soportado: {op}")
            df_temp = df_temp[mascara]
        
        if df_temp.empty:
            messagebox.showwarning("Sin resultados", "La combinación de filtros no devuelve datos.")
            return
        
        # Actualizar DataFrame global
        global df
        df = df_temp
        messagebox.showinfo("Filtros aplicados", f"Se han cargado {len(df)} filas.\nPuede cerrar esta ventana.")
        ventana_filtros.destroy()
        tree = ttk.Treeview(Ventana, columns=list(df.columns), show="headings") # Mostrar en la pantalla principal los datos importados
        vsb = ttk.Scrollbar(Ventana, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)

        for col in df.columns:
                tree.heading(col, text=col)
                tree.column(col, width=100)
        for _, row in df.iterrows():
                tree.insert("", tk.END, values=tuple(row))
                tree.place(x=1, y=10, width=1080, height=430)
                vsb.place(x=1070, y=10, height=430, width=20) 
    
    def restaurar_original():
        global df, df_original
        if df_original is not None:
            df = df_original.copy()
            messagebox.showinfo("Restaurado", "Se restauraron todos los datos originales.")
            ventana_filtros.destroy()
        else:
            messagebox.showinfo("Sin respaldo", "No hay datos originales para restaurar.")
    
    tk.Button(frame_acciones, text="✅ Aplicar filtros", command=aplicar_filtros, bg="lightblue", width=15).pack(side=tk.LEFT, padx=10)
    tk.Button(frame_acciones, text="🔄 Restaurar original", command=restaurar_original, bg="lightcoral", width=15).pack(side=tk.LEFT, padx=10)
    tk.Button(frame_acciones, text="❌ Cerrar", command=ventana_filtros.destroy, width=10).pack(side=tk.LEFT, padx=10)    
            
# ------------------------------------------------------------
# VENTANAS DE ANÁLISIS Y ESTADÍSTICAS
# ------------------------------------------------------------
def abrir_ventana_Resumen_General():
    global df
    
    ventana_hija = tk.Toplevel(Ventana)
    ventana_hija.title("Resumen General")
    ventana_hija.geometry("1000x400")
    
    # Agregar contenido a la ventana hija 
    etiqueta = tk.Label(ventana_hija, text="RESUMEN ESTADISTICO DE LOS DATOS")
    etiqueta.pack(pady=30)
    # Mapeo de términos estadísticos al español 
    traduccion = {
    'count': 'Conteo:',
    'mean': 'Media:',
    'std': 'Desviación estándar:',
    'min': 'Valor mínimo:',
    '25%': '25% percentil:',
    '50%': 'Mediana (50%):',
    '75%': '75% percentil:',
    'max': 'Valor máximo:',
    'unique': 'Valores únicos:',
    'top': 'Valor más frecuente:',
    'freq': 'Frecuencia:'
    }
    columnas_seleccionadas = ['Turno','Surtido','Peso', 'Medida','Lote','Bobina','Clasificación','Defecto']  # columnas seleccionadas para mostrar el resumen
    resumen = df[columnas_seleccionadas].describe(include="all")# Generar el resumen solo para esas columnas
    resumen = resumen.rename(index=traduccion)
    resumen_str = resumen.to_string(na_rep='')
    
    text_area = scrolledtext.ScrolledText(ventana_hija, wrap=tk.WORD, width=300, height=12, font=("Courier", 10))
    text_area.pack(padx=10, pady=10) # Crear un widget de texto con scroll
    text_area.insert(tk.INSERT, resumen_str)    # Insertar el resumen
    text_area.config(state=tk.DISABLED)  #  hacer el texto solo lectura
                
    # --- Funciones de exportación ---   
    def exportar_datos_completos():
        """Exporta el DataFrame actual (con filtros aplicados) a Excel o CSV"""
        ruta = filedialog.asksaveasfilename(
            title="Guardar datos completos",
            initialfile="Exportación Datos Calidad", 
            defaultextension=".xlsx",
            filetypes=[
                ("Archivo Excel", "*.xlsx"),
                ("Archivo CSV", "*.csv"),
                ("Todos los archivos", "*.*")
            ]
        )
        if ruta:
            try:
                if ruta.endswith('.csv'):
                    df.to_csv(ruta, index=False, encoding='utf-8-sig')
                else:
                    df.to_excel(ruta, index=False, engine='openpyxl')
                messagebox.showinfo("Exportación exitosa", f"Datos guardados en:\n{ruta}")
            except Exception as e:
                messagebox.showerror("Error al exportar", f"No se pudo guardar:\n{e}")
        ventana_hija.lift()          # Trae la ventana al frente
        ventana_hija.focus_force()            
    
    def exportar_resumen():
        """Exporta el resumen estadístico a TXT o Excel"""
        ruta = filedialog.asksaveasfilename(
        title="Guardar resumen estadístico",
        initialfile="Resumen estadístico de los Datos", 
        defaultextension=".xlsx",      # extensión por defecto 
        filetypes=[
            ("Archivo Excel", "*.xlsx"),
            ("Archivo de texto", "*.txt"),
            ("CSV", "*.csv"),
            ("Todos los archivos", "*.*")
        ])
        if ruta:
            try:
                if ruta.endswith('.txt'):
                    # Guardar como texto plano 
                    with open(ruta, 'w', encoding='utf-8') as f:
                        f.write(resumen_str)
                elif ruta.endswith('.csv'):
                    # Guardar el DataFrame resumen (antes de .to_string) a CSV
                    # Pero resumen_str ya es string. Mejor usar el DataFrame original 'resumen'
                    resumen.to_csv(ruta, encoding='utf-8-sig')
                else:  # .xlsx o cualquier otra extensión -> Excel
                    # El objeto 'resumen' es un DataFrame con el resumen (describe)
                    resumen.to_excel(ruta, engine='openpyxl')
                    messagebox.showinfo("Exportación exitosa", f"Resumen guardado en:\n{ruta}")
            except Exception as e:
                    messagebox.showerror("Error al exportar", f"No se pudo guardar:\n{e}")
        ventana_hija.lift()          # Trae la ventana al frente    
        ventana_hija.focus_force()
    
    # --- Botones en un frame horizontal ---
    frame_botones = tk.Frame(ventana_hija)
    frame_botones.pack(pady=10)
    
    btn_exportar_datos = tk.Button(frame_botones, text="📁 Exportar datos (Excel/CSV)",
                                   command=exportar_datos_completos,
                                   bg="lightgreen", font=("Arial", 10, "bold"))
    btn_exportar_datos.pack(side=tk.LEFT, padx=5)
    
    btn_exportar_resumen = tk.Button(frame_botones, text="📄 Exportar resumen estadístico",
                                     command=exportar_resumen,
                                     bg="lightyellow", font=("Arial", 10, "bold"))
    btn_exportar_resumen.pack(side=tk.LEFT, padx=5)
    
    btn_cerrar = tk.Button(frame_botones, text="Cerrar",
                           command=ventana_hija.destroy,
                           bg="lightblue", fg="darkblue",
                           font=("Arial", 10, "bold"), width=10)
    btn_cerrar.pack(side=tk.LEFT, padx=5)
       
def abrir_ventana_NC():
    global df
    ventana_hija = tk.Toplevel(Ventana)
    ventana_hija.title("Producciones no conformes")
    ventana_hija.geometry("600x400+300+40")

    etiqueta = tk.Label(ventana_hija, text="Estadística de Producciones no conformes")
    etiqueta.pack(pady=5)

    # Calcular estadísticas   . 
    tasa_nc_media = df["Es_No_Conforme"].mean()  # 0-1
    contenido = "---- PROMEDIO DE LAS PRODUCCIONES NO CONFORMES ----\n"
    contenido += f"Tasa de No Conformidad global: {tasa_nc_media:.4f}\n\n"

    contenido += "Por surtido - Promedio y cantidad de producciones No Conformes:\n"
    grupo = df.groupby("Surtido")["Es_No_Conforme"].agg(["mean", "count"])
    grupo = grupo.rename(columns={'mean': 'Promedio', 'count': 'Cantidad'})
    # Guardamos una copia del DataFrame original (numérico) para exportar a CSV/Excel
    grupo_export = grupo.copy()
    grupo['Promedio'] = grupo['Promedio'].apply(lambda x: f"{x*100:.2f}%")
    contenido += grupo.to_string() + "\n"

    total_nc = df["Es_No_Conforme"].sum()
    tasa_nc_porc = tasa_nc_media * 100
    contenido += f"\nTotal general:\n"
    contenido += f"  Promedio de No Conformidad: {tasa_nc_porc:.2f}%\n"
    contenido += f"  Cantidad total de No Conformes: {total_nc}\n"
    contenido += f"  Total de filas analizadas: {len(df)}"

    # Widget de texto con scroll 
    #jkhhgsdjkgh jgj jklj Mi Bella Durmiente se me durmió otra vez jjj
    text_area = scrolledtext.ScrolledText(ventana_hija, wrap=tk.WORD, width=80, height=10, font=("Courier", 10))
    text_area.pack(padx=10, pady=10, fill=tk.BOTH, expand=True)
    text_area.insert(tk.INSERT, contenido)
    text_area.config(state=tk.DISABLED)

    # --- Función de exportación  ---
    def exportar_resumen():
        ruta = filedialog.asksaveasfilename(
            title="Guardar Estadística de Producciones no conformes",
            initialfile="Estadística de Producciones no conformes",
            defaultextension=".xlsx",
            filetypes=[
                ("Archivo Excel", "*.xlsx"),
                ("Archivo de texto", "*.txt"),
                ("CSV", "*.csv"),
                ("Todos los archivos", "*.*")
            ]
        )
        if not ruta: 
            return
        try:
            if ruta.endswith('.txt'):
                with open(ruta, 'w', encoding='utf-8') as f:
                    f.write(contenido)
            elif ruta.endswith('.csv'):        
                grupo_export.to_csv(ruta, encoding='utf-8-sig')
            else:  # Excel
                with pd.ExcelWriter(ruta, engine='openpyxl') as writer:
                    grupo_export.to_excel(writer, sheet_name='Por Surtido', index=True)
                    totales_df = pd.DataFrame({
                        'Concepto': ['Promedio global (%)', 'Total No Conformes', 'Total filas'],
                        'Valor': [tasa_nc_porc, total_nc, len(df)]  
                    })
                    totales_df.to_excel(writer, sheet_name='Totales', index=False)
            messagebox.showinfo("Exportación exitosa", f"Resumen guardado en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error al exportar", f"No se pudo guardar:\n{e}")
        ventana_hija.lift()          # Trae la ventana al frente
        ventana_hija.focus_force()    

    # Botones
    frame_botones = tk.Frame(ventana_hija)
    frame_botones.pack(pady=10)

    btn_exportar = tk.Button(frame_botones, text="📄 Exportar Estadística",
                             command=exportar_resumen, bg="lightyellow", font=("Arial", 10, "bold"))
    btn_exportar.pack(side=tk.LEFT, padx=5)

    btn_cerrar = tk.Button(frame_botones, text="Cerrar", command=ventana_hija.destroy,
                           bg="lightblue", fg="darkblue", font=("Arial", 10, "bold"), width=10)
    btn_cerrar.pack(side=tk.LEFT, padx=5)
    
def abrir_ventana_kpi():
    global df
    ventana_hija = tk.Toplevel(Ventana)
    ventana_hija.title("KPIs diarios")
    ventana_hija.geometry("600x500+300+40")

    etiqueta = tk.Label(ventana_hija, text="Estadística de Indicadores Diarios")
    etiqueta.pack(pady=5)

    # Calcular KPIs diarios (datos numéricos originales)
    kpi = df.groupby("Fecha").agg(
        total_bobinas=("Bobina", "nunique"),
        nc=("Es_No_Conforme", "sum"),
        tasa_nc=("Es_No_Conforme", "mean")
    )

    # Copia para exportación (numérica, sin formato)
    kpi_export = kpi.copy()
    kpi_export = kpi_export.rename(columns={
        'total_bobinas': 'Total Bobinas',
        'nc': 'No Conformes',
        'tasa_nc': 'Tasa NC (num)'
    })

    # Traducir y formatear para mostrar    
    kpi = kpi.rename(columns={
        'total_bobinas': 'Total Bobinas',
        'nc': 'No Conformes',
        'tasa_nc': 'Tasa NC'
    })
    kpi['Tasa NC'] = kpi['Tasa NC'].apply(lambda x: f"{x*100:.2f}%")

    # Construir contenido de texto
    contenido = "=== INDICADORES DIARIOS ===\n\n"
    contenido += kpi.to_string() + "\n\n"
    # Agregar totales generales    
    total_bobinas_gral = kpi_export['Total Bobinas'].sum()
    total_nc_gral = kpi_export['No Conformes'].sum()
    tasa_nc_gral = (total_nc_gral / (total_bobinas_gral * 1.0)) * 100 if total_bobinas_gral > 0 else 0
    contenido += "=== TOTALES GENERALES ===\n"
    contenido += f"Total de bobinas únicas (por día sumado): {total_bobinas_gral}\n"
    contenido += f"Total acumulado de No Conformes: {total_nc_gral}\n"
    contenido += f"Tasa de No Conformidad global: {tasa_nc_gral:.2f}%\n"

    # Widget de texto con scroll  esos trastornos 
    text_area = scrolledtext.ScrolledText(
        ventana_hija,
        wrap=tk.WORD,
        width=90,
        height=20,
        font=("Courier", 9)
    )
    text_area.pack(padx=10, pady=10, fill=tk.BOTH, expand=True)
    text_area.insert(tk.INSERT, contenido)
    text_area.config(state=tk.DISABLED)

    # --- Función de exportación ---
    def exportar_kpi():
        ruta = filedialog.asksaveasfilename(
            title="Guardar KPIs diarios",
            initialfile="Estadística de Indicadores Diarios",
            defaultextension=".xlsx",
            filetypes=[
                ("Archivo Excel", "*.xlsx"),
                ("Archivo de texto", "*.txt"),
                ("CSV", "*.csv"),
                ("Todos los archivos", "*.*")
            ]
        )
        if not ruta:
            return
        try:
            if ruta.endswith('.txt'):
                with open(ruta, 'w', encoding='utf-8') as f:
                    f.write(contenido)
            elif ruta.endswith('.csv'):
                kpi_export.to_csv(ruta, encoding='utf-8-sig')
            else:  # Excel
                with pd.ExcelWriter(ruta, engine='openpyxl') as writer:
                    kpi_export.to_excel(writer, sheet_name='KPIs Diarios', index=True)
                    # Añadir hoja con totales generales             
                    totales_df = pd.DataFrame({
                        'Concepto': ['Total Bobinas (días)', 'Total No Conformes', 'Tasa NC global (%)'],
                        'Valor': [total_bobinas_gral, total_nc_gral, f"{tasa_nc_gral:.2f}%"]
                    })
                    totales_df.to_excel(writer, sheet_name='Totales', index=False)
            messagebox.showinfo("Exportación exitosa", f"KPIs guardados en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error al exportar", f"No se pudo guardar:\n{e}")
        ventana_hija.lift()          # Trae la ventana al frente
        ventana_hija.focus_force()    

    # --- Botones -- 
       
    frame_botones = tk.Frame(ventana_hija)
    frame_botones.pack(pady=10)

    btn_exportar = tk.Button(frame_botones, text="📊 Exportar KPIs",
                             command=exportar_kpi,
                             bg="lightyellow", font=("Arial", 10, "bold"))
    btn_exportar.pack(side=tk.LEFT, padx=5)

    btn_cerrar = tk.Button(frame_botones, text="Cerrar",
                           command=ventana_hija.destroy,
                           bg="lightblue", fg="darkblue",
                           font=("Arial", 10, "bold"), width=10)
    btn_cerrar.pack(side=tk.LEFT, padx=5)
  
def abrir_ventana_30porc():
    global df
    ventana_hija = tk.Toplevel(Ventana)
    ventana_hija.title("Alerta de tasa de No Conformes por día")
    ventana_hija.geometry("600x500+300+40")

    etiqueta = tk.Label(ventana_hija, text="Días con tasa de No Conformes > 30%")
    etiqueta.pack(pady=5)

    # Calcular KPIs diarios (datos originales) 
    kpi = df.groupby("Fecha").agg(
        total_bobinas=("Bobina", "nunique"),
        nc=("Es_No_Conforme", "sum"),
        tasa_nc=("Es_No_Conforme", "mean")
    )

    # Copia numérica para exportar (sin filtro aún, porque el filtro se aplica después)
    kpi_completo = kpi.copy()
    kpi_completo = kpi_completo.rename(columns={
        'total_bobinas': 'Total Bobinas',
        'nc': 'No Conformes',
        'tasa_nc': 'Tasa NC (num)'
    })

    # Filtrar solo los días con tasa > 30% mañana hago un esfuerzo 
    
    alertas = kpi[kpi["tasa_nc"] > 0.30].copy()
    # Para exportación: el DataFrame filtrado (numérico)
    alertas_export = alertas.copy()
    alertas_export = alertas_export.rename(columns={
        'total_bobinas': 'Total Bobinas',
        'nc': 'No Conformes',
        'tasa_nc': 'Tasa NC (num)'
    })

    # Formatear para mostrar en pantalla
    if not alertas.empty:
        alertas_mostrar = alertas.copy()
        alertas_mostrar['tasa_nc'] = alertas_mostrar['tasa_nc'].apply(lambda x: f"{x*100:.2f}%")
        alertas_mostrar = alertas_mostrar.rename(columns={
            'total_bobinas': 'Total Bobinas',
            'nc': 'No Conformes',
            'tasa_nc': 'Tasa NC'
        })
        contenido = "=== DÍAS CON ALERTA (Tasa NC > 30%) ===\n\n"
        contenido += alertas_mostrar.to_string() + "\n\n"
        # Totales sobre los días con alerta    
        total_dias_alerta = len(alertas)
        total_bobinas_alerta = alertas['total_bobinas'].sum()
        total_nc_alerta = alertas['nc'].sum()
        contenido += f"=== RESUMEN DE ALERTAS ===\n"
        contenido += f"Días con alerta: {total_dias_alerta}\n"
        contenido += f"Total de bobinas únicas en esos días: {total_bobinas_alerta}\n"
        contenido += f"Total de No Conformes en esos días: {total_nc_alerta}\n"
    else:
        contenido = "=== NO HAY ALERTAS ===\n\n"
        contenido += "Ningún día supera el umbral del 30% de tasa de No Conformes.\n"

    # Widget de texto con scroll   
    text_area = scrolledtext.ScrolledText(
        ventana_hija,
        wrap=tk.WORD,
        width=90,
        height=20,
        font=("Courier", 9)
    )
    text_area.pack(padx=10, pady=10, fill=tk.BOTH, expand=True)
    text_area.insert(tk.INSERT, contenido)
    text_area.config(state=tk.DISABLED)

    # --- Función de exportación ---
    def exportar_alertas():
        ruta = filedialog.asksaveasfilename(
            title="Guardar Alertas (>30% NC por día)",
            initialfile="Días con tasa de No Conformes mayor 30%",
            defaultextension=".xlsx",
            filetypes=[
                ("Archivo Excel", "*.xlsx"),
                ("Archivo de texto", "*.txt"),
                ("CSV", "*.csv"),
                ("Todos los archivos", "*.*")
            ]
        )
        if not ruta:
            return
        try:
            if ruta.endswith('.txt'):
                with open(ruta, 'w', encoding='utf-8') as f:
                    f.write(contenido)
            elif ruta.endswith('.csv'):
                if not alertas_export.empty:
                    alertas_export.to_csv(ruta, encoding='utf-8-sig')
                else:
                    # Crear un DataFrame vacío con las columnas esperadas
                    pd.DataFrame(columns=['Total Bobinas', 'No Conformes', 'Tasa NC (num)']).to_csv(ruta, index=False)
            else:  # Excel
                with pd.ExcelWriter(ruta, engine='openpyxl') as writer:
                    if not alertas_export.empty:
                        alertas_export.to_excel(writer, sheet_name='Alertas >30%', index=True)
                    else:
                        pd.DataFrame({'Mensaje': ['No hay días con tasa >30%']}).to_excel(writer, sheet_name='Alertas', index=False)
                    # Hoja de resumen
                    resumen_df = pd.DataFrame({
                        'Concepto': ['Umbral aplicado', 'Días con alerta', 'Total bobinas (días alerta)', 'Total NC (días alerta)'],
                        'Valor': ['>30%', len(alertas) if not alertas.empty else 0,
                                  alertas['total_bobinas'].sum() if not alertas.empty else 0,
                                  alertas['nc'].sum() if not alertas.empty else 0]
                    })
                    resumen_df.to_excel(writer, sheet_name='Resumen', index=False)
            messagebox.showinfo("Exportación exitosa", f"Alertas guardadas en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error al exportar", f"No se pudo guardar:\n{e}")
        ventana_hija.lift()          # Trae la ventana al frente
        ventana_hija.focus_force()    

    # --- Botones ---
    frame_botones = tk.Frame(ventana_hija)
    frame_botones.pack(pady=10)

    btn_exportar = tk.Button(frame_botones, text="⚠️ Exportar Alertas",
                             command=exportar_alertas,
                             bg="lightyellow", font=("Arial", 10, "bold"))
    btn_exportar.pack(side=tk.LEFT, padx=5)

    btn_cerrar = tk.Button(frame_botones, text="Cerrar",
                           command=ventana_hija.destroy,
                           bg="lightblue", fg="darkblue",
                           font=("Arial", 10, "bold"), width=10)
    btn_cerrar.pack(side=tk.LEFT, padx=5)   

def mostrar_ventana_outliers_peso():
    global df

    # Asegurar que la columna Peso es numérica 
    if not pd.api.types.is_numeric_dtype(df['Peso']):
        df['Peso'] = pd.to_numeric(df['Peso'], errors='coerce')

    # Función interna para detectar outliers 
    def detect_outliers_iqr(df, col, group_col):
        q1 = df.groupby(group_col)[col].transform("quantile", 0.25)
        q3 = df.groupby(group_col)[col].transform("quantile", 0.75)
        iqr = q3 - q1
        lower = q1 - 1.5 * iqr
        upper = q3 + 1.5 * iqr
        return (df[col] < lower) | (df[col] > upper)

    # Agregar columna de outlier al DataFrame (solo para visualización)
    df_temp = df.copy()
    df_temp["Peso_outlier"] = detect_outliers_iqr(df_temp, "Peso", "Surtido")

    # Filtrar outliers    sabes tenemos mañana comprar algo para por la mañana
    outliers_total = df_temp[df_temp["Peso_outlier"]]

    # Casos especiales
    perfectas_outliers = df_temp[(df_temp["Peso_outlier"]) & (df_temp["Clasificación"] == "Perfectas")]
    NC_outliers = df_temp[(df_temp["Peso_outlier"]) & (df_temp["Clasificación"] == "No Conformes")]

    # --- Construcción del contenido de texto (igual que antes) ---
    contenido = "=== DETECCIÓN DE VALORES ATIPICOS EN PESO POR SURTIDO ===\n\n"

    contenido += f"📊 Total de filas analizadas: {len(df_temp)}\n"
    contenido += f"⚠️  Total de Valores Atípicos detectados: {len(outliers_total)}\n"
    contenido += f"🔍 Porcentaje de Valores Atípicos: {len(outliers_total)/len(df_temp)*100:.2f}%\n\n"

    if len(outliers_total) > 0:
        contenido += "=== RESUMEN DE VALORES ATIPICOS POR SURTIDO ===\n"
        resumen = outliers_total.groupby("Surtido").agg(
            cantidad_outliers=("Peso", "count"),
            peso_minimo=("Peso", "min"),
            peso_maximo=("Peso", "max"),
            peso_promedio=("Peso", "mean")
        ).round(2)
        contenido += resumen.to_string() + "\n\n"

        contenido += "=== DETALLE DE VALORES ATIPICOS (primeros 15 registros) ===\n"
        columnas_detalle = ["Fecha", "Surtido", "Bobina", "Peso", "Clasificación", "Defecto"]
        columnas_existentes = [col for col in columnas_detalle if col in outliers_total.columns]
        if len(outliers_total) > 15:
            contenido += outliers_total[columnas_existentes].head(15).to_string() + "\n"
            contenido += f"... y {len(outliers_total)-15} registros más.\n\n"
        else:
            contenido += outliers_total[columnas_existentes].to_string() + "\n\n"
    else:
        contenido += "✅ No se encontraron valores atípicos en ninguna surtido.\n\n"

    contenido += "=== ANÁLISIS ESPECIAL: PESOS ATIPICOS CLASIFICADOS COMO 'PERFECTAS' ===\n"
    if len(perfectas_outliers) > 0:
        contenido += f"⚠️ Se encontraron {len(perfectas_outliers)} pesos anómalos en productos clasificados como 'Perfectas'.\n"
        contenido += "\nDetalle de esos registros:\n"
        col_perfectas = ["Fecha", "Surtido", "Bobina", "Peso", "Defecto"]
        col_existentes_perf = [col for col in col_perfectas if col in perfectas_outliers.columns]
        contenido += perfectas_outliers[col_existentes_perf].to_string() + "\n\n"
    else:
        contenido += "✅ No hay registros que sean Valores atípicos y a la vez 'Perfectas'.\n\n"

    contenido += "=== ANÁLISIS ESPECIAL: PESOS ATIPICOS CLASIFICADOS COMO 'NO CONFORMES' ===\n"
    if len(NC_outliers) > 0:
        contenido += f"⚠️ Se encontraron {len(NC_outliers)} pesos anómalos en productos clasificados como 'NO CONFORMES'.\n"
        contenido += "Estos registros merecen revisión porque un peso fuera de rango normal es un problema.\n"
        contenido += "\nDetalle de esos registros:\n"
        col_NC = ["Fecha", "Surtido", "Bobina", "Peso", "Defecto"]
        col_existentes_NC = [col for col in col_NC if col in NC_outliers.columns]
        contenido += NC_outliers[col_existentes_NC].to_string() + "\n"
    else:
        contenido += "✅ No hay registros que sean Valores atípicos y a la vez 'NO CONFORMES'.\n"

    # --- Crear ventana ---
    ventana_outliers = tk.Toplevel(Ventana)
    ventana_outliers.title("Análisis de Valores Atípicos en Peso")
    ventana_outliers.geometry("1000x700")

    # Widget de texto con scroll        
    text_area = scrolledtext.ScrolledText(
        ventana_outliers,
        wrap=tk.WORD,
        width=110,
        height=30,
        font=("Courier", 9)
    )
    text_area.pack(padx=10, pady=10)#, fill=tk.BOTH, expand=True)
    text_area.insert(tk.INSERT, contenido)
    text_area.config(state=tk.DISABLED)

    # --- Preparar DataFrames para exportación (numéricos, sin formatos) ---
    # Para CSV/Excel exportamos los outliers totales con sus columnas originales
    if not outliers_total.empty:
        export_df = outliers_total[["Fecha", "Surtido", "Bobina", "Peso", "Clasificación", "Defecto"]].copy()
        # Asegurar que la columna Peso sea numérica 
    else:
        export_df = pd.DataFrame(columns=["Fecha", "Surtido", "Bobina", "Peso", "Clasificación", "Defecto"])

    # --- Función de exportación ---
    def exportar_outliers():
        ruta = filedialog.asksaveasfilename(
            title="Guardar análisis de valores atípicos",
            initialfile="Valores atípicos por Surtido",
            defaultextension=".xlsx",
            filetypes=[
                ("Archivo Excel", "*.xlsx"),
                ("Archivo de texto", "*.txt"),
                ("CSV", "*.csv"),
                ("Todos los archivos", "*.*")
            ]
        )
        if not ruta:
            return
        try:
            if ruta.endswith('.txt'):
                with open(ruta, 'w', encoding='utf-8') as f:
                    f.write(contenido)
            elif ruta.endswith('.csv'):
                export_df.to_csv(ruta, index=False, encoding='utf-8-sig')
            else:  # Excel
                with pd.ExcelWriter(ruta, engine='openpyxl') as writer:
                    export_df.to_excel(writer, sheet_name='Valores Atípicos', index=False)
                    # Hoja con resumen por surtido
                    if not outliers_total.empty:
                        resumen_export = outliers_total.groupby("Surtido").agg(
                            Cantidad=("Peso", "count"),
                            Peso_Mínimo=("Peso", "min"),
                            Peso_Máximo=("Peso", "max"),
                            Peso_Promedio=("Peso", "mean")
                        ).round(2)
                        resumen_export.to_excel(writer, sheet_name='Resumen por Surtido')
                    # Hoja con outliers "Perfectas"         
                    if not perfectas_outliers.empty:
                        perfectas_export = perfectas_outliers[["Fecha", "Surtido", "Bobina", "Peso", "Defecto"]]
                        perfectas_export.to_excel(writer, sheet_name='Perfectas Atípicas', index=False)
                    # Hoja con outliers "No Conformes" 
                    if not NC_outliers.empty:
                        nc_export = NC_outliers[["Fecha", "Surtido", "Bobina", "Peso", "Defecto"]]
                        nc_export.to_excel(writer, sheet_name='No Conformes Atípicas', index=False)
            messagebox.showinfo("Exportación exitosa", f"Análisis guardado en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error al exportar", f"No se pudo guardar:\n{e}")
        ventana_outliers.lift()          # Trae la ventana al frente
        ventana_outliers.focus_force()    
        

    # --- Botones ---
    frame_botones = tk.Frame(ventana_outliers)
    frame_botones.pack(pady=10)

    btn_exportar = tk.Button(frame_botones, text="📊 Exportar análisis",
                             command=exportar_outliers,
                             bg="lightyellow", font=("Arial", 10, "bold"))
    btn_exportar.pack(side=tk.LEFT, padx=5)

    btn_cerrar = tk.Button(frame_botones, text="Cerrar",
                           command=ventana_outliers.destroy,
                           bg="lightblue", fg="darkblue",
                           font=("Arial", 10, "bold"), width=10)
    btn_cerrar.pack(side=tk.LEFT, padx=5)


def mostrar_estadisticas_por_lote():
    global df

    # Verificar que las columnas necesarias existen
    if "Lote" not in df.columns:
        messagebox.showerror("Error", "La columna 'Lote' no existe en los datos.")
        return
    if "Es_No_Conforme" not in df.columns:
        messagebox.showerror("Error", "La columna 'Es_No_Conforme' no existe en los datos.")
        return

    # Agrupar por lote  
    lote_stats = df.groupby("Lote").agg(
        Cant=("Bobina", "count"),          # cantidad de bobinas  por lote
        defectos=("Es_No_Conforme", "sum")
    )
    lote_stats["p"] = lote_stats["defectos"] / lote_stats["Cant"]

    # DataFrame numérico para exportar (sin formato porcentual)     
    lote_stats_export = lote_stats.copy()
    lote_stats_export = lote_stats_export.rename(columns={
        'Cant': 'Cantidad',
        'defectos': 'No_Conformes',
        'p': 'Tasa_NC'
    })

    # Formatear la columna 'p' como porcentaje para mostrar     
    lote_stats["tasa_defectos"] = lote_stats["p"].apply(lambda x: f"{x*100:.2f}%")

    # Ordenar por tasa de defectos descendente para detectar lotes problemáticos
    lote_stats_ordenado = lote_stats.sort_values("p", ascending=False)

    # Construir contenido   
    contenido = "=== ESTADÍSTICAS POR LOTE ===\n\n"
    contenido += f"Total de lotes analizados: {len(lote_stats)}\n"
    contenido += f"Total de bobinas (filas): {lote_stats['Cant'].sum()}\n"
    contenido += f"Total de defectos (NC): {lote_stats['defectos'].sum()}\n"
    contenido += f"Tasa global de defectos: {lote_stats['defectos'].sum()/lote_stats['Cant'].sum()*100:.2f}%\n\n"

    contenido += "=== DETALLE POR LOTE (ordenado por tasa de defectos descendente) ===\n"
    tabla = lote_stats_ordenado[["Cant", "defectos", "tasa_defectos"]]
    contenido += tabla.to_string() + "\n"

    lotes_con_defectos = lote_stats[lote_stats["defectos"] > 0]
    if len(lotes_con_defectos) > 0:
        contenido += f"\n=== LOTES CON DEFECTOS ({len(lotes_con_defectos)} lotes) ===\n"
        contenido += lotes_con_defectos[["Cant", "defectos", "tasa_defectos"]].to_string()
    else:
        contenido += "\n✅ Ningún lote presenta defectos."

    # Crear ventana
    ventana_lotes = tk.Toplevel(Ventana)
    ventana_lotes.title("Estadísticas por Lote")
    ventana_lotes.geometry("750x450+200+40")

    # Widget de texto con scroll (ahora con fill y expand)
    text_area = scrolledtext.ScrolledText(
        ventana_lotes,
        wrap=tk.WORD,
        width=100,
        height=25,
        font=("Courier", 9)
    )
    text_area.pack(padx=10, pady=10)#, fill=tk.BOTH, expand=True)
    text_area.insert(tk.INSERT, contenido)
    text_area.config(state=tk.DISABLED)

    # --- Función de exportación ---
    def exportar_lotes():
        ruta = filedialog.asksaveasfilename(
            title="Guardar estadísticas por lote",
            initialfile="Estadísticas por lote",
            defaultextension=".xlsx",
            filetypes=[
                ("Archivo Excel", "*.xlsx"),
                ("Archivo de texto", "*.txt"),
                ("CSV", "*.csv"),
                ("Todos los archivos", "*.*")
            ]
        )
        if not ruta:
            return
        try:
            if ruta.endswith('.txt'):
                with open(ruta, 'w', encoding='utf-8') as f:
                    f.write(contenido)
            elif ruta.endswith('.csv'):
                lote_stats_export.to_csv(ruta, encoding='utf-8-sig')
            else:  # Excel
                with pd.ExcelWriter(ruta, engine='openpyxl') as writer:
                    lote_stats_export.to_excel(writer, sheet_name='Lotes', index=True)
                    # Hoja de resumen general 
                    resumen_df = pd.DataFrame({
                        'Concepto': ['Total lotes', 'Total bobinas', 'Total defectos', 'Tasa global defectos (%)'],
                        'Valor': [
                            len(lote_stats),
                            lote_stats['Cant'].sum(),
                            lote_stats['defectos'].sum(),
                            f"{lote_stats['defectos'].sum()/lote_stats['Cant'].sum()*100:.2f}"
                        ]
                    })
                    resumen_df.to_excel(writer, sheet_name='Resumen', index=False)
            messagebox.showinfo("Exportación exitosa", f"Estadísticas guardadas en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error al exportar", f"No se pudo guardar:\n{e}")
        ventana_lotes.lift()          # Trae la ventana al frente
        ventana_lotes.focus_force()    

    # --- Botones ---           
    frame_botones = tk.Frame(ventana_lotes)
    frame_botones.pack(pady=10)

    btn_exportar = tk.Button(frame_botones, text="📊 Exportar estadísticas",
                             command=exportar_lotes,
                             bg="lightyellow", font=("Arial", 10, "bold"))
    btn_exportar.pack(side=tk.LEFT, padx=5)

    btn_cerrar = tk.Button(frame_botones, text="Cerrar",
                           command=ventana_lotes.destroy,
                           bg="lightblue", fg="darkblue",
                           font=("Arial", 10, "bold"), width=10)
    btn_cerrar.pack(side=tk.LEFT, padx=5)
        
# ------------------------------------------------------------
# GRÁFICOS
# ------------------------------------------------------------
def Gráfico_dist_peso_clasif(hue=None, notch=False, palette="Set2", figsize=None):
      
    if figsize is None:
        fig = plt.figure()
    else:
        fig = plt.figure(figsize=figsize)
    
    # Llamada a boxplot condicional: solo se pasa palette si hue no es None
    if hue is not None:
        sns.boxplot(data=df, x="Clasificación", y="Peso", 
                    hue=hue, notch=notch, palette=palette,
                    width=0.6, fliersize=4, linewidth=1.2)
    else:
        sns.boxplot(data=df, x="Clasificación", y="Peso", 
                    notch=notch, width=0.6, fliersize=4, linewidth=1.2)
    
    plt.title("Distribución del Peso por Clasificación")
    plt.xlabel("Clasificación")
    plt.ylabel("Peso")
    plt.grid(axis='y', linestyle='--', alpha=0.5)
    
    # Maximizar ventana (código original)
    try:
        manager = plt.get_current_fig_manager()
        if hasattr(manager, 'window'):
            if hasattr(manager.window, 'state'):
                manager.window.state('zoomed')
            elif hasattr(manager.window, 'showMaximized'):
                manager.window.showMaximized()
        elif hasattr(manager, 'frame'):
            manager.frame.Maximize(True)
    except:
        pass
    
    plt.tight_layout()
    plt.show()


def Gráfico_Análisis_def():
    ##3-Análisis de defectos (Pareto)
    defectos = df[df["Defecto"].notna()]["Defecto"].value_counts()
    # Gráfico de Pareto             
    plt.figure()
    defectos.plot(kind="bar")
    plt.title("Frecuencia de defectos")
    # Acumulado                               
    defectos_cum = defectos.cumsum() / defectos.sum() * 100
    defectos_cum.plot(secondary_y=True, color="red", marker="o")
   
     # Maximizar ventana
    try:
        manager = plt.get_current_fig_manager()
        # Para TkAgg (backend por defecto en muchos)
        if hasattr(manager, 'window'):
            if hasattr(manager.window, 'state'):
                # Tkinter
                manager.window.state('zoomed')
            elif hasattr(manager.window, 'showMaximized'):
                # Qt
                manager.window.showMaximized()
        # Otra alternativa para backends
        elif hasattr(manager, 'frame'):
            manager.frame.Maximize(True)
    except:
        pass  # Si no se puede maximizar, se muestra con tamaño normal
    
    plt.tight_layout()
    plt.show()

def Gráfico_Tasa_NC():
    #Análisis temporal y de turnos
    tabla = pd.crosstab(df["Día"], df["Turno"], values=df["Es_No_Conforme"], aggfunc="mean")
    sns.heatmap(tabla, annot=True, fmt=".0%") #Tasa NC por día de semana y turno 
    plt.title("Tasa de No Conformidades por día de la semana y turno")  # Título fijo sin condicional
    plt.xlabel("Turno")
    plt.ylabel("Día de la Semana")
     # Maximizar ventana 
    try:
        manager = plt.get_current_fig_manager()
        # Para TkAgg (backend por defecto en muchos)
        if hasattr(manager, 'window'):
            if hasattr(manager.window, 'state'):
                # Tkinter
                manager.window.state('zoomed')
            elif hasattr(manager.window, 'showMaximized'):
                # Qt
                manager.window.showMaximized()
        # Otra alternativa para backends    
        
        elif hasattr(manager, 'frame'):
            manager.frame.Maximize(True)
    except:
        pass  # Si no se puede maximizar, se muestra con tamaño normal
    
    plt.tight_layout()
    plt.show()

def Gráfico_NC_tiempo():
    df.groupby("Fecha")["Es_No_Conforme"].mean().plot() #Evolución en el tiempo (si hay más fechas)
    plt.title("Evolución en el tiempo de las No Conformidades")  # Título fijo sin condicional
    plt.xlabel("Fecha")
    plt.ylabel("Tasa de No Conformidades")
     # Maximizar ventana 
    try:
        manager = plt.get_current_fig_manager()
        # Para TkAgg (backend por defecto en muchos)
        if hasattr(manager, 'window'):
            if hasattr(manager.window, 'state'):
                # Tkinter
                manager.window.state('zoomed')
            elif hasattr(manager.window, 'showMaximized'):
                # Qt
                manager.window.showMaximized()
        # Otra alternativa para backends
        elif hasattr(manager, 'frame'):
            manager.frame.Maximize(True)
    except:
        pass  # Si no se puede maximizar, se muestra con tamaño normal
    
    plt.tight_layout()
    plt.show()

def Gráfico_correl_Var():
    corr = df[["Peso", "Es_No_Conforme","Medida","Lote"]].corr()
    sns.heatmap(corr, annot=True)
    plt.title("Análisis de correlación entre variables")
    # Maximizar ventana 
    try:
        manager = plt.get_current_fig_manager()
        # Para TkAgg (backend por defecto en muchos)
        if hasattr(manager, 'window'):
            if hasattr(manager.window, 'state'):
                # Tkinter
                manager.window.state('zoomed')
            elif hasattr(manager.window, 'showMaximized'):
                # Qt
                manager.window.showMaximized()
        # Otra alternativa para backends
        elif hasattr(manager, 'frame'):
            manager.frame.Maximize(True)
    except:
        pass  # Si no se puede maximizar, se muestra con tamaño normal
    
    plt.tight_layout()
    plt.show()

# ------------------------------------------------------------
# INTERFAZ PRINCIPAL (MENÚS Y VENTANA)
# ------------------------------------------------------------
Ventana = tk.Tk() # Crear la ventana principal (root window)
Ventana.title("Control de la Calidad Producción de Papel") #Configurar un título para la ventana
Ventana.state('zoomed') # Maximizar la ventana (solo Windows)

icono_path = resource_path("icono.png")
icono = tk.PhotoImage(file=icono_path)

logo_path = resource_path("logo.bmp")
imagen = Image.open(logo_path)


Ventana.iconphoto(True, icono)# Reemplaza "icono.png" con la ruta de tu archivo

menu_bar = tk.Menu(Ventana) 
Ventana.config(menu=menu_bar)  # Asignar la barra de menú a la ventana

menu_archivo = tk.Menu(menu_bar, tearoff=0)
menu_archivo.add_command(label="Importar datos(Fichero Excell)", command=seleccionar_archivo)
menu_archivo.add_command(label="Determinar el Período de Análisis", command=filtrar_por_período) 
menu_archivo.add_command(label="Filtrar los Datos", command=abrir_ventana_filtros) 
#menu_archivo.add_separator() 
#menu_archivo.add_command(label="Salir", command=Ventana.quit) 

menu_2 = tk.Menu(menu_bar, tearoff=0)
menu_2.add_command(label="Resumen General de los Datos", command=abrir_ventana_Resumen_General)
menu_2.add_command(label="Producciones no conformes", command=abrir_ventana_NC)
menu_2.add_separator() 
menu_2.add_command(label="Cálculo de KPIs diarios", command=abrir_ventana_kpi)
menu_2.add_command(label="Alerta de tasa de No Conformes > 30 porciento en un día", command=abrir_ventana_30porc)
menu_2.add_command(label="Valores Atípicos de peso dentro de cada surtido", command=mostrar_ventana_outliers_peso)
menu_2.add_command(label="Análisis por Lotes de Producción", command=mostrar_estadisticas_por_lote)

menu_3 = tk.Menu(menu_bar, tearoff=0)
menu_3.add_command(label="Distribución de pesos por clasificación", command=Gráfico_dist_peso_clasif)
menu_3.add_command(label="Análisis de defectos (Pareto)", command=Gráfico_Análisis_def)
menu_3.add_command(label="Tasa de No Conformes por día de semana y turno", command=Gráfico_Tasa_NC)
menu_3.add_command(label="Evolución en el tiempo de las No Conformes", command=Gráfico_NC_tiempo)
menu_3.add_command(label="Análisis de correlación entre variables numéricas", command=Gráfico_correl_Var)

menu_salir = tk.Menu(menu_bar, tearoff=0)
menu_salir.add_command(label="Salir", command=Ventana.quit)

menu_bar.add_cascade(label="Datos", menu=menu_archivo)
menu_bar.add_cascade(label="Análisis", menu=menu_2)
menu_bar.add_cascade(label="Gráficos", menu=menu_3)
menu_bar.add_cascade(label="Salida", menu=menu_salir)

#Cargar imagen          
#imagen = Image.open(subdirectorio+"\logo.bmp")
imagen_tk = ImageTk.PhotoImage(imagen)
# Etiqueta que muestra la imagen
label_imagen = tk.Label(Ventana, image=imagen_tk)
label_imagen.pack(expand=True)  # expand=True centra en el espacio disponible

Ventana.mainloop() #Iniciar el "bucle de eventos"