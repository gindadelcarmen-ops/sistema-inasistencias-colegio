Sistema de Gestión de Inasistencias Escolares
<p align="center">
<img src="demo.gif" alt="Demostración de la aplicación" width="800">
</p>

Descripción del Proyecto
Este es un sistema de escritorio diseñado para optimizar la gestión de datos académicos en un entorno escolar. Su objetivo es reemplazar los métodos de registro manual con una herramienta digital robusta y fácil de usar.

La aplicación está construida con Python y Tkinter para la interfaz gráfica, y utiliza una base de datos SQLite para el almacenamiento local y portátil de la información. Su arquitectura se divide en dos módulos principales para facilitar un flujo de trabajo eficiente.

Módulos Principales
Gestión de Estudiantes: Permite el registro, edición y eliminación de los datos de los estudiantes. Muestra un resumen de inasistencias en tiempo real y soporta la importación/exportación de datos en formato Excel.

Registro de Inasistencias: Facilita el registro de las ausencias y las clasifica como justificadas o no justificadas.

Tecnologías Utilizadas
Python: El lenguaje de programación principal.

Tkinter: Biblioteca estándar para crear la interfaz gráfica de usuario.

Pandas: Usada para la manipulación y procesamiento de datos.

SQLite3: Motor de base de datos ligero para el almacenamiento de la información.

openpyxl: Librería para la gestión de archivos .xlsx de Excel.

Ibaba Code Pro: Herramienta utilizada para el desarrollo del proyecto.

</br>

Cómo Ejecutar el Proyecto
Clonar el repositorio:
git clone https://github.com/gindadelcarmen-ops/sistema-inasistencias-colegio.git

Instalar las dependencias:
pip install -r requirements.txt

Ejecutar el archivo principal:
python colegio_app_db.py
