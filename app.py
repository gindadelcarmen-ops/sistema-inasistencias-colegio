import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
from collections import defaultdict
import datetime
import os
import sqlite3 # Importar el módulo para SQLite

class ColegioApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Gestión de Inasistencias - Colegio Inmaculada Concepción")
        self.root.geometry("1000x700")

        # Configurar un tema moderno para los widgets
        style = ttk.Style(self.root)
        style.theme_use('clam')
        
        # Colores y estilos
        bg_color = '#F0F0F0'
        main_color = '#007BFF'
        accent_color = '#28A745'
        delete_color = '#DC3545'
        edit_color = '#FFC107'
        text_color = '#212529'

        self.root.configure(bg=bg_color)
        style.configure('TNotebook', background=bg_color, borderwidth=0)
        style.configure('TNotebook.Tab', background='#CCCCCC', foreground=text_color, font=('Helvetica', 10, 'bold'))
        style.map('TNotebook.Tab', background=[('selected', main_color)], foreground=[('selected', 'white')])
        
        # Botones y frames con estilo
        style.configure('TFrame', background=bg_color)
        style.configure('Treeview.Heading', font=('Helvetica', 10, 'bold'), background='#0056b3', foreground='white')
        style.configure('Treeview', font=('Helvetica', 9), rowheight=25)
        
        style.configure('Import.TButton', background=main_color, foreground='white', font=('Helvetica', 10, 'bold'))
        style.map('Import.TButton', background=[('active', '#0056b3')])
        
        style.configure('Export.TButton', background=main_color, foreground='white', font=('Helvetica', 10, 'bold'))
        style.map('Export.TButton', background=[('active', '#0056b3')])
        
        style.configure('Add.TButton', background=accent_color, foreground='white', font=('Helvetica', 10, 'bold'))
        style.map('Add.TButton', background=[('active', '#218838')])

        style.configure('Edit.TButton', background=edit_color, foreground=text_color, font=('Helvetica', 10, 'bold'))
        style.map('Edit.TButton', background=[('active', '#e0a800')])
        
        style.configure('Delete.TButton', background=delete_color, foreground='white', font=('Helvetica', 10, 'bold'))
        style.map('Delete.TButton', background=[('active', '#c82333')])

        # --- Variables para la persistencia de datos (ahora un solo archivo de base de datos) ---
        self.db_path = 'colegio.db'
        self.conn = None
        self.cursor = None

        # --- Datos de la aplicación (se llenarán desde la base de datos) ---
        self.estudiantes = []
        self.asistencias = []

        # --- Configurar y cargar la base de datos y la interfaz de usuario ---
        self.setup_database()

        # --- Crear pestañas ---
        self.tab_control = ttk.Notebook(root)
        self.tab_estudiantes = ttk.Frame(self.tab_control)
        self.tab_asistencias = ttk.Frame(self.tab_control)
        self.tab_control.add(self.tab_estudiantes, text='Estudiantes')
        self.tab_control.add(self.tab_asistencias, text='Asistencias')
        self.tab_control.pack(expand=1, fill='both')

        # Configurar cada pestaña
        self.setup_tab_asistencias()
        self.setup_tab_estudiantes()

        # --- Ahora que la interfaz está lista, cargar los datos ---
        self.cargar_datos_al_inicio()

        # --- Llama a la función 'on_closing' cuando el usuario cierra la ventana ---
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    # ----------------------------------------------------------------------
    # --- Configuración y Conexión a la Base de Datos ---
    # ----------------------------------------------------------------------
    def setup_database(self):
        """Crea la conexión a la base de datos y define las tablas."""
        try:
            self.conn = sqlite3.connect(self.db_path)
            self.cursor = self.conn.cursor()
            
            self.cursor.execute('''
                CREATE TABLE IF NOT EXISTS estudiantes (
                    cedula TEXT PRIMARY KEY,
                    nombres TEXT,
                    apellidos TEXT,
                    año TEXT,
                    seccion TEXT
                )
            ''')

            self.cursor.execute('''
                CREATE TABLE IF NOT EXISTS asistencias (
                    cedula_estudiante TEXT,
                    fecha TEXT,
                    justificada TEXT,
                    FOREIGN KEY(cedula_estudiante) REFERENCES estudiantes(cedula) ON DELETE CASCADE
                )
            ''')
            self.conn.commit()
            print("Base de datos configurada correctamente.")
        except sqlite3.Error as e:
            messagebox.showerror("Error de Base de Datos", f"Error al configurar la base de datos:\n{e}")
            self.root.destroy()

    # ----------------------------------------------------------------------
    # --- Pestaña de Estudiantes ---
    # ----------------------------------------------------------------------
    def setup_tab_estudiantes(self):
        frame = self.tab_estudiantes

        btn_frame = ttk.Frame(frame)
        btn_frame.pack(pady=10)

        ttk.Button(btn_frame, text="Importar desde Excel", style='Import.TButton', command=self.importar_estudiantes).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Exportar a Excel", style='Export.TButton', command=self.exportar_estudiantes).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Agregar Estudiante", style='Add.TButton', command=self.agregar_estudiante_manual).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Editar Estudiante", style='Edit.TButton', command=self.editar_estudiante).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Eliminar Estudiante", style='Delete.TButton', command=self.eliminar_estudiante).pack(side=tk.LEFT, padx=5)

        columns = ("Cédula", "Nombres", "Apellidos", "Año", "Sección", "Inasistencias")
        self.tree_estudiantes = ttk.Treeview(frame, columns=columns, show='headings')
        for col in columns:
            self.tree_estudiantes.heading(col, text=col)
            if col == "Inasistencias":
                self.tree_estudiantes.column(col, width=100, anchor=tk.CENTER)
            else:
                self.tree_estudiantes.column(col, width=150)
        self.tree_estudiantes.pack(expand=1, fill='both', padx=10, pady=5)
        # La llamada a refrescar_tabla_estudiantes() se movió a cargar_datos_al_inicio()
        # self.refrescar_tabla_estudiantes()

    def importar_estudiantes(self):
        file_path = filedialog.askopenfilename(filetypes=[("Archivos Excel", "*.xlsx *.xls")])
        if not file_path:
            return
        try:
            df = pd.read_excel(file_path)
            required_cols = {'cedula', 'nombres', 'apellidos', 'año', 'seccion'}
            if not required_cols.issubset(set(df.columns.str.lower())):
                messagebox.showerror("Error", f"El archivo debe contener las columnas: {', '.join(required_cols)}")
                return
            
            # Reemplazar los datos existentes en la base de datos
            self.cursor.execute('DELETE FROM estudiantes')
            self.cursor.execute('DELETE FROM asistencias') # Eliminar inasistencias para evitar inconsistencias
            
            for _, row in df.iterrows():
                self.cursor.execute('''
                    INSERT OR REPLACE INTO estudiantes (cedula, nombres, apellidos, año, seccion)
                    VALUES (?, ?, ?, ?, ?)
                ''', (str(row['cedula']), row['nombres'], row['apellidos'], str(row['año']), row['seccion']))
            
            self.conn.commit()
            self.cargar_datos_al_inicio()
            messagebox.showinfo("Éxito", "Estudiantes importados correctamente.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo importar el archivo:\n{e}")

    def exportar_estudiantes(self):
        try:
            # Leer los datos de la base de datos para exportarlos
            df = pd.read_sql_query("SELECT * FROM estudiantes", self.conn)
            if df.empty:
                messagebox.showwarning("Advertencia", "No hay estudiantes para exportar.")
                return
            
            file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Archivos Excel", "*.xlsx *.xls")])
            if not file_path:
                return
            
            df.to_excel(file_path, index=False)
            messagebox.showinfo("Éxito", "Estudiantes exportados correctamente.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo exportar el archivo:\n{e}")

    def agregar_estudiante_manual(self):
        ventana = tk.Toplevel(self.root)
        ventana.title("Agregar Estudiante")
        ventana.configure(bg='#FFFFFF')
        
        secciones_values = ['A', 'B', 'C']
        años_values = ['1er año', '2do año', '3er año', '4to año', '5to año']

        labels = ["Cédula", "Nombres", "Apellidos", "Año", "Sección"]
        entries = {}

        for i, label in enumerate(labels):
            tk.Label(ventana, text=label, bg='#FFFFFF').grid(row=i, column=0, padx=10, pady=5, sticky='w')
            if label == "Sección":
                seccion_combo = ttk.Combobox(ventana, values=secciones_values, state="readonly")
                seccion_combo.grid(row=i, column=1, padx=10, pady=5, sticky='ew')
                seccion_combo.set('A')
                entries[label.lower()] = seccion_combo
            elif label == "Año":
                año_combo = ttk.Combobox(ventana, values=años_values, state="readonly")
                año_combo.grid(row=i, column=1, padx=10, pady=5, sticky='ew')
                año_combo.set('1er año')
                entries[label.lower()] = año_combo
            else:
                entry = tk.Entry(ventana)
                entry.grid(row=i, column=1, padx=10, pady=5, sticky='ew')
                entries[label.lower()] = entry

        def guardar():
            cedula = entries['cédula'].get().strip()
            nombres = entries['nombres'].get().strip()
            apellidos = entries['apellidos'].get().strip()
            año = entries['año'].get().strip()
            seccion = entries['sección'].get().strip()

            if not (cedula and nombres and apellidos and año and seccion):
                messagebox.showwarning("Advertencia", "Todos los campos son obligatorios.")
                return

            try:
                self.cursor.execute('SELECT cedula FROM estudiantes WHERE cedula = ?', (cedula,))
                if self.cursor.fetchone():
                    messagebox.showwarning("Advertencia", "Ya existe un estudiante con esa cédula.")
                    return

                self.cursor.execute('''
                    INSERT INTO estudiantes (cedula, nombres, apellidos, año, seccion)
                    VALUES (?, ?, ?, ?, ?)
                ''', (cedula, nombres, apellidos, año, seccion))
                self.conn.commit()
                self.cargar_datos_al_inicio()
                messagebox.showinfo("Éxito", "Estudiante agregado correctamente.")
                ventana.destroy()
            except sqlite3.Error as e:
                messagebox.showerror("Error", f"Error al guardar el estudiante:\n{e}")

        ttk.Button(ventana, text="Guardar", style='Add.TButton', command=guardar).grid(row=len(labels), column=0, columnspan=2, pady=10)
        ventana.grid_columnconfigure(1, weight=1)

    def editar_estudiante(self):
        selected_item = self.tree_estudiantes.focus()
        if not selected_item:
            messagebox.showwarning("Advertencia", "Por favor, seleccione un estudiante para editar.")
            return

        item_values = self.tree_estudiantes.item(selected_item, 'values')
        cedula_original = item_values[0]
        
        estudiante_a_editar = next((est for est in self.estudiantes if est['cedula'] == cedula_original), None)
        if not estudiante_a_editar:
            messagebox.showerror("Error", "Estudiante no encontrado.")
            return

        ventana = tk.Toplevel(self.root)
        ventana.title("Editar Estudiante")
        ventana.configure(bg='#FFFFFF')

        secciones_values = ['A', 'B', 'C']
        años_values = ['1er año', '2do año', '3er año', '4to año', '5to año']

        labels = ["Cédula", "Nombres", "Apellidos", "Año", "Sección"]
        entries = {}

        for i, label in enumerate(labels):
            tk.Label(ventana, text=label, bg='#FFFFFF').grid(row=i, column=0, padx=10, pady=5, sticky='w')
            if label == "Sección":
                seccion_combo = ttk.Combobox(ventana, values=secciones_values, state="readonly")
                seccion_combo.grid(row=i, column=1, padx=10, pady=5, sticky='ew')
                seccion_combo.set(estudiante_a_editar['seccion'])
                entries[label.lower()] = seccion_combo
            elif label == "Año":
                año_combo = ttk.Combobox(ventana, values=años_values, state="readonly")
                año_combo.grid(row=i, column=1, padx=10, pady=5, sticky='ew')
                año_combo.set(estudiante_a_editar['año'])
                entries[label.lower()] = año_combo
            else:
                entry = tk.Entry(ventana)
                entry.grid(row=i, column=1, padx=10, pady=5, sticky='ew')
                entry.insert(0, estudiante_a_editar[label.lower()])
                entries[label.lower()] = entry

        def guardar_cambios():
            nueva_cedula = entries['cédula'].get().strip()
            nuevos_nombres = entries['nombres'].get().strip()
            nuevos_apellidos = entries['apellidos'].get().strip()
            nuevo_año = entries['año'].get().strip()
            nueva_seccion = entries['sección'].get().strip()

            if not (nueva_cedula and nuevos_nombres and nuevos_apellidos and nuevo_año and nueva_seccion):
                messagebox.showwarning("Advertencia", "Todos los campos son obligatorios.")
                return

            try:
                if nueva_cedula != cedula_original:
                    self.cursor.execute('SELECT cedula FROM estudiantes WHERE cedula = ?', (nueva_cedula,))
                    if self.cursor.fetchone():
                        messagebox.showwarning("Advertencia", "Ya existe un estudiante con esa nueva cédula.")
                        return
                    
                # Actualizar el estudiante en la tabla 'estudiantes'
                self.cursor.execute('''
                    UPDATE estudiantes SET cedula = ?, nombres = ?, apellidos = ?, año = ?, seccion = ?
                    WHERE cedula = ?
                ''', (nueva_cedula, nuevos_nombres, nuevos_apellidos, nuevo_año, nueva_seccion, cedula_original))
                
                # Actualizar la cédula en la tabla 'asistencias' para mantener la consistencia
                if nueva_cedula != cedula_original:
                    self.cursor.execute('''
                        UPDATE asistencias SET cedula_estudiante = ?
                        WHERE cedula_estudiante = ?
                    ''', (nueva_cedula, cedula_original))
                
                self.conn.commit()
                self.cargar_datos_al_inicio()
                messagebox.showinfo("Éxito", "Estudiante actualizado correctamente.")
                ventana.destroy()
            except sqlite3.Error as e:
                messagebox.showerror("Error", f"Error al actualizar el estudiante:\n{e}")
        
        ttk.Button(ventana, text="Guardar Cambios", style='Edit.TButton', command=guardar_cambios).grid(row=len(labels), column=0, columnspan=2, pady=10)
        ventana.grid_columnconfigure(1, weight=1)
        
    def eliminar_estudiante(self):
        selected_item = self.tree_estudiantes.focus()
        if not selected_item:
            messagebox.showwarning("Advertencia", "Por favor, seleccione un estudiante para eliminar.")
            return

        item_values = self.tree_estudiantes.item(selected_item, 'values')
        cedula_a_eliminar = item_values[0]
        
        confirmacion = messagebox.askyesno("Confirmar Eliminación", 
                                           f"¿Está seguro que desea eliminar a {item_values[1]} {item_values[2]}?\n"
                                           "Se eliminarán también todas sus inasistencias.")
        
        if confirmacion:
            try:
                # Eliminar el estudiante y sus inasistencias
                self.cursor.execute('DELETE FROM estudiantes WHERE cedula = ?', (cedula_a_eliminar,))
                self.cursor.execute('DELETE FROM asistencias WHERE cedula_estudiante = ?', (cedula_a_eliminar,))
                self.conn.commit()
                self.cargar_datos_al_inicio()
                messagebox.showinfo("Éxito", "Estudiante y sus inasistencias han sido eliminados.")
            except sqlite3.Error as e:
                messagebox.showerror("Error", f"Error al eliminar el estudiante:\n{e}")

    def refrescar_tabla_estudiantes(self):
        for row in self.tree_estudiantes.get_children():
            self.tree_estudiantes.delete(row)
        
        conteo_inasistencias = defaultdict(int)
        for inasistencia in self.asistencias:
            conteo_inasistencias[inasistencia['cedula']] += 1

        for est in self.estudiantes:
            cedula = est['cedula']
            num_inasistencias = conteo_inasistencias[cedula]
            self.tree_estudiantes.insert("", tk.END, values=(est['cedula'], est['nombres'], est['apellidos'], est['año'], est['seccion'], num_inasistencias))
        
        self.refrescar_tabla_asistencias()

    # ----------------------------------------------------------------------
    # --- Pestaña de Asistencias ---
    # ----------------------------------------------------------------------
    def setup_tab_asistencias(self):
        frame = self.tab_asistencias
        
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(pady=10)
        
        ttk.Button(btn_frame, text="Registrar Inasistencia", style='Add.TButton', command=self.registrar_inasistencia).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Importar Inasistencias", style='Import.TButton', command=self.importar_asistencias).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Exportar Inasistencias", style='Export.TButton', command=self.exportar_asistencias).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Editar Inasistencia", style='Edit.TButton', command=self.editar_inasistencia).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Eliminar Inasistencia", style='Delete.TButton', command=self.eliminar_inasistencia).pack(side=tk.LEFT, padx=5)

        columns = ("Cédula", "Nombres", "Apellidos", "Fecha", "Justificada")
        self.tree_asistencias = ttk.Treeview(frame, columns=columns, show='headings')
        for col in columns:
            self.tree_asistencias.heading(col, text=col)
            self.tree_asistencias.column(col, width=150)
        
        self.tree_asistencias.pack(expand=1, fill='both', padx=10, pady=5)
        
    def registrar_inasistencia(self):
        if not self.estudiantes:
            messagebox.showwarning("Advertencia", "Primero debe agregar estudiantes.")
            return

        ventana = tk.Toplevel(self.root)
        ventana.title("Registrar Inasistencia")
        ventana.configure(bg='#FFFFFF')

        tk.Label(ventana, text="Estudiante:", bg='#FFFFFF').grid(row=0, column=0, padx=10, pady=5, sticky='w')
        
        estudiantes_display = [f"{est['nombres']} {est['apellidos']} ({est['cedula']})" for est in self.estudiantes]
        estudiante_combo = ttk.Combobox(ventana, values=estudiantes_display, state="readonly")
        estudiante_combo.grid(row=0, column=1, padx=10, pady=5, sticky='ew')
        if estudiantes_display:
            estudiante_combo.current(0)

        tk.Label(ventana, text="Fecha (DD-MM-YYYY):", bg='#FFFFFF').grid(row=1, column=0, padx=10, pady=5, sticky='w')
        fecha_entry = tk.Entry(ventana)
        fecha_entry.insert(0, datetime.date.today().strftime("%d-%m-%Y"))
        fecha_entry.grid(row=1, column=1, padx=10, pady=5, sticky='ew')
        
        justificada_var = tk.BooleanVar()
        tk.Checkbutton(ventana, text="Inasistencia Justificada", variable=justificada_var, bg='#FFFFFF').grid(row=2, columnspan=2, padx=5, pady=5)
        
        def guardar_inasistencia():
            selected_estudiante_str = estudiante_combo.get()
            fecha_str = fecha_entry.get().strip()
            justificada = justificada_var.get()

            if not selected_estudiante_str:
                messagebox.showwarning("Advertencia", "Debe seleccionar un estudiante.")
                return

            try:
                cedula = selected_estudiante_str.split('(')[-1].replace(')', '')
                fecha = datetime.datetime.strptime(fecha_str, "%d-%m-%Y").date()

                self.cursor.execute('''
                    INSERT INTO asistencias (cedula_estudiante, fecha, justificada)
                    VALUES (?, ?, ?)
                ''', (cedula, fecha.strftime("%Y-%m-%d"), "Sí" if justificada else "No"))
                self.conn.commit()
                
                self.cargar_datos_al_inicio()
                messagebox.showinfo("Éxito", "Inasistencia registrada correctamente.")
                ventana.destroy()
            except ValueError:
                messagebox.showerror("Error", "Formato de fecha incorrecto. Use DD-MM-YYYY.")
            except sqlite3.Error as e:
                messagebox.showerror("Error", f"Error al guardar la inasistencia:\n{e}")

        ttk.Button(ventana, text="Guardar", style='Add.TButton', command=guardar_inasistencia).grid(row=3, columnspan=2, pady=10)
        ventana.grid_columnconfigure(1, weight=1)
        
    def importar_asistencias(self):
        file_path = filedialog.askopenfilename(filetypes=[("Archivos Excel", "*.xlsx *.xls")])
        if not file_path:
            return
        try:
            df = pd.read_excel(file_path)
            required_cols = {'cedula', 'nombres', 'apellidos', 'fecha', 'justificada'}
            if not required_cols.issubset(set(df.columns.str.lower())):
                messagebox.showerror("Error", f"El archivo debe contener las columnas: {', '.join(required_cols)}")
                return
            
            # Eliminar inasistencias existentes antes de importar
            self.cursor.execute('DELETE FROM asistencias')
            
            for _, row in df.iterrows():
                self.cursor.execute('''
                    INSERT INTO asistencias (cedula_estudiante, fecha, justificada)
                    VALUES (?, ?, ?)
                ''', (str(row['cedula']), str(row['fecha']), str(row['justificada'])))
            
            self.conn.commit()
            self.cargar_datos_al_inicio()
            messagebox.showinfo("Éxito", "Inasistencias importadas correctamente.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo importar el archivo:\n{e}")

    def exportar_asistencias(self):
        try:
            # Leer los datos de la base de datos para exportarlos
            df = pd.read_sql_query("SELECT T1.cedula, T1.nombres, T1.apellidos, T2.fecha, T2.justificada FROM estudiantes AS T1 JOIN asistencias AS T2 ON T1.cedula = T2.cedula_estudiante", self.conn)
            if df.empty:
                messagebox.showwarning("Advertencia", "No hay inasistencias para exportar.")
                return
            
            file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Archivos Excel", "*.xlsx *.xls")])
            if not file_path:
                return
            
            df.to_excel(file_path, index=False)
            messagebox.showinfo("Éxito", "Inasistencias exportadas correctamente.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo exportar el archivo:\n{e}")

    def refrescar_tabla_asistencias(self):
        for row in self.tree_asistencias.get_children():
            self.tree_asistencias.delete(row)
        
        for inasistencia in self.asistencias:
            self.tree_asistencias.insert("", tk.END, values=(
                inasistencia['cedula'], 
                inasistencia['nombres'], 
                inasistencia['apellidos'], 
                inasistencia['fecha'], 
                inasistencia['justificada']
            ))

    def editar_inasistencia(self):
        selected_item = self.tree_asistencias.focus()
        if not selected_item:
            messagebox.showwarning("Advertencia", "Por favor, seleccione una inasistencia para editar.")
            return
        
        item_values = self.tree_asistencias.item(selected_item, 'values')
        cedula = item_values[0]
        fecha_str = item_values[3]
        
        inasistencia_a_editar = next((inas for inas in self.asistencias if inas['cedula'] == cedula and inas['fecha'] == fecha_str), None)
        if not inasistencia_a_editar:
            messagebox.showerror("Error", "Inasistencia no encontrada.")
            return

        ventana = tk.Toplevel(self.root)
        ventana.title("Editar Inasistencia")
        ventana.configure(bg='#FFFFFF')

        tk.Label(ventana, text="Estudiante:", bg='#FFFFFF').grid(row=0, column=0, padx=10, pady=5, sticky='w')
        estudiantes_display = [f"{est['nombres']} {est['apellidos']} ({est['cedula']})" for est in self.estudiantes]
        estudiante_combo = ttk.Combobox(ventana, values=estudiantes_display, state="readonly")
        estudiante_combo.grid(row=0, column=1, padx=10, pady=5, sticky='ew')
        
        estudiante_actual = f"{item_values[1]} {item_values[2]} ({item_values[0]})"
        if estudiante_actual in estudiantes_display:
            estudiante_combo.set(estudiante_actual)

        tk.Label(ventana, text="Fecha (DD-MM-YYYY):", bg='#FFFFFF').grid(row=1, column=0, padx=10, pady=5, sticky='w')
        fecha_entry = tk.Entry(ventana)
        fecha_entry.insert(0, datetime.datetime.strptime(fecha_str, "%Y-%m-%d").strftime("%d-%m-%Y"))
        fecha_entry.grid(row=1, column=1, padx=10, pady=5, sticky='ew')
        
        justificada_var = tk.BooleanVar(value=(item_values[4] == "Sí"))
        tk.Checkbutton(ventana, text="Inasistencia Justificada", variable=justificada_var, bg='#FFFFFF').grid(row=2, columnspan=2, padx=5, pady=5)
        
        def guardar_cambios():
            selected_estudiante_str = estudiante_combo.get()
            nueva_fecha_str = fecha_entry.get().strip()
            nueva_justificada = justificada_var.get()
            
            if not selected_estudiante_str:
                messagebox.showwarning("Advertencia", "Debe seleccionar un estudiante.")
                return

            try:
                nueva_cedula = selected_estudiante_str.split('(')[-1].replace(')', '')
                nueva_fecha = datetime.datetime.strptime(nueva_fecha_str, "%d-%m-%Y").date()

                self.cursor.execute('''
                    UPDATE asistencias SET cedula_estudiante = ?, fecha = ?, justificada = ?
                    WHERE cedula_estudiante = ? AND fecha = ?
                ''', (nueva_cedula, nueva_fecha.strftime("%Y-%m-%d"), "Sí" if nueva_justificada else "No", cedula, fecha_str))
                self.conn.commit()
                
                self.cargar_datos_al_inicio()
                messagebox.showinfo("Éxito", "Inasistencia actualizada correctamente.")
                ventana.destroy()
            except ValueError:
                messagebox.showerror("Error", "Formato de fecha incorrecto. Use DD-MM-YYYY.")
            except sqlite3.Error as e:
                messagebox.showerror("Error", f"Ocurrió un error inesperado:\n{e}")
                
        ttk.Button(ventana, text="Guardar Cambios", style='Edit.TButton', command=guardar_cambios).grid(row=3, columnspan=2, pady=10)
        ventana.grid_columnconfigure(1, weight=1)

    def eliminar_inasistencia(self):
        selected_item = self.tree_asistencias.focus()
        if not selected_item:
            messagebox.showwarning("Advertencia", "Por favor, seleccione una inasistencia para eliminar.")
            return

        item_values = self.tree_asistencias.item(selected_item, 'values')
        cedula_a_eliminar = item_values[0]
        fecha_a_eliminar = item_values[3]

        confirmacion = messagebox.askyesno("Confirmar Eliminación", 
                                           f"¿Está seguro que desea eliminar la inasistencia del estudiante con cédula {cedula_a_eliminar} en la fecha {fecha_a_eliminar}?")
        
        if confirmacion:
            try:
                self.cursor.execute('DELETE FROM asistencias WHERE cedula_estudiante = ? AND fecha = ?', (cedula_a_eliminar, fecha_a_eliminar))
                self.conn.commit()
                self.cargar_datos_al_inicio()
                messagebox.showinfo("Éxito", "Inasistencia eliminada correctamente.")
            except sqlite3.Error as e:
                messagebox.showerror("Error", f"Error al eliminar la inasistencia:\n{e}")

    # ----------------------------------------------------------------------
    # --- Funciones de Persistencia de Datos con SQLite ---
    # ----------------------------------------------------------------------
    def cargar_datos_al_inicio(self):
        """Carga los datos de las tablas de la base de datos a las listas de la aplicación."""
        try:
            # Cargar estudiantes
            self.cursor.execute("SELECT cedula, nombres, apellidos, año, seccion FROM estudiantes")
            estudiantes_data = self.cursor.fetchall()
            self.estudiantes = [{'cedula': row[0], 'nombres': row[1], 'apellidos': row[2], 'año': row[3], 'seccion': row[4]} for row in estudiantes_data]
            
            # Cargar asistencias
            self.cursor.execute("SELECT cedula_estudiante, fecha, justificada FROM asistencias")
            asistencias_data = self.cursor.fetchall()
            
            # Unir datos para mostrar nombres y apellidos en la tabla de asistencias
            estudiantes_map = {est['cedula']: est for est in self.estudiantes}
            self.asistencias = []
            for row in asistencias_data:
                cedula = row[0]
                if cedula in estudiantes_map:
                    est = estudiantes_map[cedula]
                    self.asistencias.append({
                        'cedula': cedula,
                        'nombres': est['nombres'],
                        'apellidos': est['apellidos'],
                        'fecha': row[1],
                        'justificada': row[2]
                    })
            
            print("Datos cargados desde la base de datos.")
            self.refrescar_tabla_estudiantes()
            self.refrescar_tabla_asistencias()
        except sqlite3.Error as e:
            print(f"Error al cargar datos: {e}")
            messagebox.showerror("Error de Carga", f"No se pudo cargar la información de la base de datos:\n{e}")

    def on_closing(self):
        """Cierra la conexión a la base de datos al cerrar la ventana."""
        if self.conn:
            self.conn.close()
            print("Conexión a la base de datos cerrada.")
        self.root.destroy()

if __name__ == "__main__":
    root = tk.Tk()
    app = ColegioApp(root)
    root.mainloop()