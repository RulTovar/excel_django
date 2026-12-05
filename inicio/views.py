from django.shortcuts import render
from openpyxl import load_workbook # Cargar archivo Excel
from pathlib import Path # Ruta de la carpeta del proyecto
from django.conf import settings # Configuración del proyecto

# Crear vista
def index(request):
    # Ruta del archivo
    ruta_excel = (Path(settings.BASE_DIR) / 'inicio' / 'data' / 'datos.xlsx')

    alumnos = []

    # Abrir el archivo Excel
    libro = load_workbook(filename=ruta_excel,data_only=False) # Abrir el archivo Excel
    # Seleccionar la hoja activa
    hoja = libro.active

    # Iterar sobre las filas de la hoja
    for fila in hoja.iter_rows(min_row=2, values_only=True):
        # Evitar filas vacías
        if not fila or not fila[0]:  # Verificar si la fila está vacía o si el primer elemento es None
            continue

        # Crear un diccionario para cada alumno
        nombre = fila[0]
        grado = fila[1]
        calificacion1 = fila[2]
        calificacion2 = fila[3]
        calificacion3 = fila[4]

        # Calcular promedio
        calificaciones = [calificacion1, calificacion2, calificacion3]

        if all(isinstance(n, (int, float)) for n in calificaciones):
            promedio = round(sum(calificaciones) / 3,2)

            # Criterio de aprobación
            estatus = ("Aprobado" if promedio >= 6 else "Reprobado")

            alumnos.append({
                'nombre': nombre,
                'grado': grado,
                'calificacion1': calificacion1,
                'calificacion2': calificacion2,
                'calificacion3': calificacion3,
                'promedio': promedio,
                'estatus': estatus
            })

    libro.close()  # Cerrar el archivo Excel

    contexto = {
        'alumnos': alumnos,
        'total_alumnos': len(alumnos),
    }

    return render(request, 'index.html', contexto) 
