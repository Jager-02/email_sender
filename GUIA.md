# Notificador Académico — Colegio Mesoamericano

Sistema de automatización que lee un reporte de tareas pendientes desde Excel, cruza los datos con una base de contactos en JSON, y envía un correo HTML consolidado a cada padre de familia. Disponible con interfaz gráfica o desde la terminal.

---

## Compatibilidad

| Sistema Operativo | Interfaz Gráfica (`gui.py`) | Terminal (`main.py`) |
|---|---|---|
| **Linux** | ✅ (requiere instalar `python3-tk`) | ✅ |
| **Windows 10/11** | ✅ (tkinter incluido en Python) | ✅ |
| **macOS** | ✅ (tkinter incluido en Python) | ✅ |

> En Windows y macOS no es necesario instalar ningún paquete adicional del sistema. Python incluye tkinter por defecto.

---

## Requisitos previos

- **Python 3.9 o superior**
  - Linux: `python3 --version`
  - Windows/macOS: descargar desde [python.org](https://www.python.org/downloads/)
- **En Linux únicamente:** instalar tkinter para la interfaz gráfica:
  ```bash
  sudo apt-get install -y python3-tk
  ```

---

## Estructura del proyecto

```
email_sender/
│
├── gui.py              # Interfaz gráfica (modo recomendado)
├── main.py             # Script de terminal (modo automatización/cron)
│
├── estudiantes.json    # Base de datos de contactos
├── tareas.xlsx         # Reporte de tareas (se genera fuera del programa)
│
├── .env                # Credenciales SMTP (debes crearlo tú)
├── .env.example        # Plantilla para crear el .env
│
├── requirements.txt    # Dependencias Python
├── run.sh              # Lanzador en Linux/macOS
├── run.bat             # Lanzador en Windows
└── venv/               # Entorno virtual (generado en la instalación)
```

---

## Instalación

### Linux / macOS

```bash
# 1. Entrar a la carpeta del proyecto
cd Documents/email_sender

# 2. Crear el entorno virtual
python3 -m venv venv

# 3. Instalar dependencias
venv/bin/pip install -r requirements.txt

# 4. Solo en Linux — instalar tkinter
sudo apt-get install -y python3-tk
```

### Windows

Abrir **PowerShell** o **CMD** en la carpeta del proyecto:

```powershell
# 1. Crear el entorno virtual
python -m venv venv

# 2. Instalar dependencias
venv\Scripts\pip install -r requirements.txt
```

---

## Configuración inicial (obligatoria)

### 1. Crear el archivo `.env`

Copia la plantilla y edítala con tus datos reales:

```bash
# Linux/macOS
cp .env.example .env

# Windows
copy .env.example .env
```

Abre `.env` con cualquier editor de texto y completa:

```env
SMTP_HOST=smtp.gmail.com
SMTP_PORT=587
SMTP_USER=tucorreo@gmail.com
SMTP_PASSWORD=abcd efgh ijkl mnop
```

> **Importante:** La contraseña NO es tu contraseña normal de Google. Debes generar una **Contraseña de Aplicación**. Ver la sección de ayuda más abajo.

---

### 2. Completar `estudiantes.json`

Este archivo contiene los datos de contacto de los padres. Edítalo con los datos reales de tus estudiantes:

```json
{
  "estudiantes": [
    {
      "nombre_completo": "Ana García López",
      "grado": "5to Bachillerato",
      "seccion": "A",
      "padre_tutor": "Carlos García",
      "email_padre": "carlos.garcia@gmail.com"
    },
    {
      "nombre_completo": "Diego Cuestas",
      "grado": "5to Bachillerato",
      "seccion": "A",
      "padre_tutor": "Roberto Cuestas",
      "email_padre": "roberto.cuestas@gmail.com"
    }
  ]
}
```

> El campo `nombre_completo` debe coincidir **exactamente** (mayúsculas, tildes, espacios) con la columna `Estudiante` del Excel.

---

### 3. Preparar `tareas.xlsx`

El archivo Excel debe tener al menos estas columnas con esos nombres exactos:

| Estudiante | Curso | Actividad | Fecha_Entrega |
|---|---|---|---|
| Ana García López | Matemáticas | Ejercicios pág. 45-47 | 2026-05-10 |
| Ana García López | Física | Laboratorio #3 | 2026-05-12 |
| Diego Cuestas | Matemáticas | Examen de recuperación | 2026-05-08 |

- La columna `Curso` es opcional pero recomendada para identificar la materia.
- Un mismo estudiante puede aparecer en múltiples filas (una por tarea). El programa las consolida en **un solo correo**.
- La columna `Estudiante` debe escribirse igual que en el JSON (sin errores tipográficos).

---

## Cómo ejecutar

### Modo Interfaz Gráfica (recomendado)

**Linux/macOS:**
```bash
./run.sh
```

**Windows:** doble clic en `run.bat`, o desde CMD/PowerShell:
```powershell
run.bat
```

---

### Modo Terminal (para automatización)

Útil si quieres programar el envío automático con el Programador de Tareas de Windows o `cron` en Linux.

**Linux/macOS:**
```bash
source venv/bin/activate
python main.py
```

**Windows:**
```powershell
venv\Scripts\activate
python main.py
```

---

## Cómo funciona el programa

```
tareas.xlsx          estudiantes.json
     │                      │
     ▼                      ▼
[Lee el Excel]       [Lee el JSON]
[Limpia espacios]    [Crea diccionario
                      por nombre]
           │                │
           └───────┬────────┘
                   ▼
        [Agrupa tareas por estudiante]
        [Una fila por curso → una lista]
                   │
          ┌────────┴────────┐
          │                 │
    ¿Existe en JSON?       NO → Warning en consola
          │ SÍ              └→ Continúa al siguiente
          ▼
   [Genera tabla HTML
    con todas sus tareas
    de todos los cursos]
          │
          ▼
   [Construye correo HTML
    con saludo al padre/tutor,
    grado, sección y tabla]
          │
          ▼
   [Envía por SMTP con TLS]
          │
     ┌────┴────┐
    OK        Error → Log de error, continúa
     │
   Siguiente estudiante
```

### Reglas clave

- **Un correo por estudiante**, sin importar cuántas tareas o cursos tenga.
- Si el estudiante aparece en el Excel pero no en el JSON, se registra un aviso y se omite (el proceso no se detiene).
- Si un correo falla al enviarse (error SMTP), el programa lo registra y continúa con el siguiente.
- Las credenciales nunca se guardan en el código, solo en el archivo `.env`.

---

## Interfaz gráfica — Secciones

### Archivos de entrada
Permite seleccionar `tareas.xlsx` y `estudiantes.json` con un botón de explorador de archivos. Si los archivos están en la misma carpeta que el programa, se detectan automáticamente al abrir la app.

### Configuración SMTP
Campos para servidor, puerto, usuario y contraseña. El botón **"Cargar desde .env"** importa las credenciales del archivo `.env` automáticamente. La contraseña se puede mostrar u ocultar con el botón **"Mostrar"**.

### Vista Previa
Antes de enviar, abre una ventana con la lista de estudiantes que recibirán correo, cuántas tareas tiene cada uno, en qué cursos y el email del padre. También muestra en naranja los nombres que no tienen coincidencia en el JSON.

### Enviar Correos
Pide confirmación antes de enviar. El envío ocurre en segundo plano para que la ventana no se congele. Una barra de progreso muestra el avance en tiempo real.

### Registro de actividad
Muestra cada acción con colores:
- **Verde** — correo enviado exitosamente
- **Amarillo** — estudiante omitido (no encontrado en JSON)
- **Rojo** — error SMTP o de conexión
- **Azul** — mensajes informativos

---

## Generar Contraseña de Aplicación en Gmail

La contraseña normal de Gmail no funciona con SMTP. Debes generar una contraseña de aplicación:

1. Ve a [myaccount.google.com](https://myaccount.google.com)
2. Selecciona **Seguridad**
3. Activa la **Verificación en 2 pasos** (si no la tienes)
4. Busca **"Contraseñas de aplicaciones"**
5. En "Seleccionar aplicación" elige **Correo**
6. En "Seleccionar dispositivo" elige **Otro** y escribe `email_sender`
7. Copia la contraseña de 16 caracteres que aparece
8. Pégala en el campo `SMTP_PASSWORD` del archivo `.env`

Para **Outlook / Office 365**, el servidor es `smtp.office365.com` y el puerto es `587`. La contraseña sí puede ser la normal, pero se recomienda una contraseña de aplicación igualmente.

---

## Solución de problemas

| Error | Causa probable | Solución |
|---|---|---|
| `ModuleNotFoundError: tkinter` | tkinter no instalado (Linux) | `sudo apt-get install python3-tk` |
| `SMTPAuthenticationError` | Contraseña incorrecta o no es contraseña de app | Genera una Contraseña de Aplicación en Google |
| `WARNING: 'Nombre' no encontrado` | El nombre en el Excel no coincide con el JSON | Verifica mayúsculas, tildes y espacios exactos |
| `ValueError: columnas requeridas` | El Excel no tiene las columnas esperadas | Verifica que existan `Estudiante`, `Actividad`, `Fecha_Entrega` |
| La ventana se abre pero se congela | Error en archivo de datos | Revisa el registro de actividad para ver el mensaje de error |
| `No module named 'main'` | Se ejecuta `gui.py` desde otra carpeta | Ejecutar siempre con `./run.sh` o `run.bat` desde la carpeta del proyecto |
