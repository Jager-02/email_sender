# Prompt de Desarrollo: Automatización de Correos Académicos

Actúa como un Desarrollador Python Senior. Tu tarea es generar la solución completa y el código fuente para un script de automatización urgente para el Colegio Mesoamericano. 

No debes explicar el código paso a paso ni usar placeholders. Genera directamente los archivos requeridos para que el sistema sea funcional de inmediato.

## 1. Contexto y Archivos de Entrada

El script debe procesar dos archivos locales:

### A. Base de Datos Local (`estudiantes.json`)
Contiene la información de contacto de los padres.
```json
{
  "estudiantes": [
    {
      "nombre_completo": "Diego Cuestas",
      "grado": "5to Bachillerato",
      "seccion": "A",
      "padre_tutor": "Nombre del Padre",
      "email_padre": "correo@ejemplo.com"
    }
  ]
}
```

### B. Reporte de Tareas Pendientes (`tareas.xlsx`)
Archivo de Excel extraído del sistema con al menos estas columnas:
- `Estudiante` (debe coincidir de forma exacta con `nombre_completo` del JSON).
- `Actividad` (descripción de la tarea).
- `Fecha_Entrega` (fecha límite original).

## 2. Reglas de Negocio y Lógica del Script

- **Procesamiento de Datos:** Usa `pandas` para el Excel. Aplica `.strip()` a la columna de estudiantes para evitar errores por espacios en blanco. Carga el JSON con el módulo nativo y conviértelo en un diccionario usando `nombre_completo` como llave.
- **Agrupación Estricta:** Un estudiante puede tener múltiples tareas pendientes. **NO** envíes un correo por tarea. Usa `pandas.groupby` para consolidar todas las tareas de un estudiante en una sola lista/tabla en memoria.
- **Cruce de Información:** Verifica si el estudiante del Excel existe en el JSON. Si no existe, imprime un `Warning` en consola y continúa con el siguiente.
- **Generación del Correo:** - Usa `email.mime` para formatear en HTML.
  - Asunto: `Colegio Mesoamericano - Tareas Pendientes: [Nombre del Alumno] - [Grado] [Sección]`.
  - Cuerpo: Saludo al `padre_tutor` y una tabla HTML estructurada y limpia con las tareas agrupadas.
- **Envío y Seguridad:** - Usa `smtplib`.
  - Carga credenciales SMTP usando `python-dotenv` desde un archivo `.env` (`SMTP_HOST`, `SMTP_PORT`, `SMTP_USER`, `SMTP_PASSWORD`).
  - Implementa manejo de errores (`try-except`) en la función de envío para que el loop no se rompa si un correo falla o el servidor rechaza una conexión.
- **Extras:** Por el momento esto es para cubrir 3 cursos que imparto, por lo que los estudiantes estarán en 3 disntitos cursos y el programa debe evaluar en cuantos aparece y el listado de tareas pendientes para que todo esté en un mismo correo, no se deben generar disntintos correos para cada curso, debe ser el mismo.

## 3. Entregables Requeridos

Genera y guarda en el directorio de trabajo los siguientes archivos:
1. `main.py` (Script completo, comentado y funcional).
2. `.env.example` (Plantilla de variables de entorno para que el usuario la llene).
3. `requirements.txt` (Dependencias exactas: pandas, openpyxl, python-dotenv).