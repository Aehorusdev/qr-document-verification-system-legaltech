# Sistema de Generación y Verificación de Constancias con QR

Este es un sistema híbrido (Escritorio + Cloud + Web) diseñado para automatizar la expedición de documentos oficiales (constancias administrativas) y proveer un mecanismo seguro y descentralizado de verificación en línea a través de códigos QR y firmas criptográficas SHA-256.

Desarrollado originalmente como una solución funcional para agilizar procesos institucionales, este repositorio ha sido sanitizado y reestructurado como un modelo técnico para portafolio profesional.

---

## 🏛️ Arquitectura del Sistema

El sistema se compone de tres capas integradas:

```mermaid
graph TD
    A[App de Escritorio - Python] -->|1. Modifica XML / Genera QR| B[Documento Word .docx]
    A -->|2. Escribe Fila Local| C[Excel Local - Registro]
    A -->|3. POST Async| D[Google Apps Script]
    D -->|4. Almacena Fila| E[Google Sheets Cloud]
    
    F[Usuario Escanea QR] -->|5. Consulta con Token| G[Verificador Web - GitHub Pages]
    G -->|6. GET Request| D
    D -->|7. Valida Criptográficamente| E
```

1. **Capa de Escritorio (Python / CustomTkinter):**
   * Interfaz gráfica intuitiva que valida datos de solicitantes (nombre, identificación, tipo de trámite).
   * Genera el documento Word (`.docx`) manipulando directamente su estructura XML comprimida (sin requerir dependencias pesadas como Microsoft Office instalado) y le incrusta una imagen QR de verificación.
   * Lleva una base de datos local en formato **Excel (`.xlsx`)** utilizando `openpyxl`.
   * Sincroniza datos en segundo plano hacia la nube de manera no bloqueante mediante subprocesos (`threading`).

2. **Capa de Base de Datos Cloud (Google Sheets + Apps Script):**
   * Un script en JavaScript que actúa como una API REST sin servidor (`Serverless`).
   * **Endpoint POST:** Recibe y registra las constancias emitidas por la aplicación de escritorio.
   * **Endpoint GET:** Recibe consultas de validación en tiempo real y realiza auditorías de acceso.

3. **Capa de Validación Web (HTML5 / Vanilla JavaScript):**
   * Una aplicación web estática (lista para ser desplegada en **GitHub Pages**).
   * Lee los parámetros de la URL enviados desde el código QR, recopila de forma segura la huella digital del dispositivo para evitar abusos o raspado de datos (`device fingerprinting`), y consulta a la API de Apps Script.

---

## 🔒 Capa de Seguridad y Criptografía

Para garantizar que las constancias no sean falsificadas ni manipuladas después de su emisión, el sistema implementa tres niveles de seguridad:

1. **Firma Hash SHA-256 con Sal Secreta (SALT):**
   * Al emitir el documento, el generador toma la identificación del solicitante, el correlativo del documento y un código de sal secreta (`PASS_MAESTRA`/`SALT`).
   * Calcula un hash SHA-256 único y lo trunca a 16 caracteres hexadecimales.
   * El código QR apunta al verificador web enviando la estructura: `?v=CORRELATIVO_TOKENHASH` (ej. `?v=150_A1B2C3D4E5F6G7H8`).

2. **Validación en el Servidor (Apps Script):**
   * El verificador web **nunca** expone los datos del solicitante directamente. Envía el token al Apps Script.
   * El servidor busca el correlativo en Google Sheets, obtiene la identificación almacenada, y recalcula el hash usando la sal secreta alojada del lado del servidor.
   * Si las firmas coinciden, el documento es válido. Esto previene que un atacante genere códigos QR válidos de manera independiente.

3. **Políticas de Control:**
   * **Vigencia Temporal:** Las constancias expiran automáticamente a los 90 días de emisión para proteger la privacidad del titular.
   * **Rate Limiting:** Control de peticiones (máx 10 por minuto) por huella digital del dispositivo, protegiendo al sistema contra ataques de fuerza bruta.
   * **Registro de Auditoría:** Cada escaneo (válido o fallido) registra la fecha, hora, resultado de la validación y datos técnicos del navegador para detectar anomalías.

---

## 🛠️ Stack Tecnológico

* **Escritorio:** Python 3.10+, Tkinter / CustomTkinter, openpyxl, qrcode, Pillow.
* **Backend Cloud:** Google Apps Script, JavaScript ES6.
* **Frontend Web:** HTML5, Vanilla CSS3 (Glassmorphism), JavaScript (Fetch API, Canvas Fingerprinting).

---

## 🚀 Guía de Despliegue paso a paso

### Paso 1: Configurar la Base de Datos en Google Sheets
1. Crea una hoja de cálculo nueva en Google Drive.
2. Nombra la primera pestaña como `Constancias`.
3. Ve a **Extensiones > Apps Script**.
4. Pega el contenido del archivo [`ARCHIVOS DE IMPLEMENTACIÓN/PASO_1_google_apps_script.js`](file:///home/rileystrauss/Desktop/Sistema%20de%20constancias%20v5/ARCHIVOS%20DE%20IMPLEMENTACI%C3%93N/PASO_1_google_apps_script.js).
5. Configura tus constantes:
   * Cambia `SHEET_ID` por el ID de tu hoja de cálculo (encuéntralo en la URL de tu navegador).
   * Modifica `SALT` por una frase de seguridad compleja y privada.
6. Haz clic en **Implementar > Nueva implementación**. Selecciona **Aplicación web**.
   * Ejecutar como: **Tú**.
   * Quién tiene acceso: **Cualquiera**.
7. Copia la **URL de la aplicación web** generada.

### Paso 2: Configurar el Cliente de Escritorio
1. Abre el archivo [`config.py`](file:///home/rileystrauss/Desktop/Sistema%20de%20constancias%20v5/config.py).
2. Modifica las siguientes líneas:
   * `PASS_MAESTRA`: Debe ser idéntica al `SALT` que pusiste en Apps Script.
   * `APPS_SCRIPT_URL`: Pega la URL de la aplicación web de Google Apps Script.
   * `DOMINIO_INSTITUCIONAL`: Pon la URL pública donde alojarás la web (ej. `https://tu-usuario.github.io/tu-repositorio`).

### Paso 3: Configurar el Verificador Web (GitHub Pages)
1. Abre el archivo [`ARCHIVOS DE IMPLEMENTACIÓN/index.html`](file:///home/rileystrauss/Desktop/Sistema%20de%20constancias%20v5/ARCHIVOS%20DE%20IMPLEMENTACI%C3%93N/index.html).
2. Busca la variable `APPS_SCRIPT_URL` y reemplázala con la URL de tu Apps Script.
3. Aloja este archivo `index.html` en la raíz de la rama `main` o `gh-pages` de tu repositorio de GitHub y activa GitHub Pages en la configuración.

---

## 💻 Ejecución y Pruebas Locales

1. Asegúrate de tener Python instalado y los requerimientos del archivo `requirements.txt`:
   ```bash
   pip install -r requirements.txt
   ```
2. Ejecuta el script de inicio o la app principal:
   ```bash
   python generacion_constancia.py
   ```
3. Llena el formulario con datos simulados y haz clic en **Generar Constancia**.
4. Revisa la carpeta `Constancias_Generadas/`. Encontrarás el documento `.docx` con el código QR incrustado de forma dinámica.
5. Abre el archivo Excel `Registro de constancias 2026.xlsx` para verificar el registro del correlativo local.

---

## 👥 Créditos e Integridad

* **Autor:** [ Riley Strauss / Aehorus ](https://www.linkedin.com/in/aehorus)
* **Licencia:** MIT - Libre para uso educativo, portafolio y desarrollo técnico.
