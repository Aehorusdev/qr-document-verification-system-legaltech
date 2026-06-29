# Generador y Verificador de Constancias con QR

¡Bienvenido! Este proyecto es un sistema híbrido diseñado para resolver un reto muy común: automatizar la creación de constancias oficiales y, al mismo tiempo, ofrecer un método sencillo y seguro para comprobar su validez en internet mediante códigos QR.

Originalmente nació como una solución práctica para agilizar trámites administrativos en una institución. Ahora, lo he reestructurado y documentado de forma clara para que sirva como una demostración técnica de cómo conectar herramientas de escritorio, servicios en la nube y desarrollo web en un flujo de trabajo unificado.

---

## 🏛️ ¿Cómo funciona el sistema? (Arquitectura)

Para entender cómo se conectan las piezas, podemos dividir el flujo en tres partes principales:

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

### 1. La aplicación de escritorio (Python y CustomTkinter)
Es el punto de inicio para quien administra el sistema. A través de una interfaz visual muy intuitiva, se ingresan y validan los datos de la persona solicitante (como su nombre, identificación y trámite). Al presionar el botón de generación, la aplicación modifica directamente la estructura XML interna del documento Word (`.docx`). Esto permite incrustar de forma dinámica el código QR sin necesidad de que la computadora tenga instalado Microsoft Office. En segundo plano, para que el programa no se congele, los datos se registran en una hoja de Excel local y se envían de forma segura hacia la nube.

### 2. La base de datos en la nube (Google Sheets y Apps Script)
En lugar de implementar un servidor complejo y costoso, decidí utilizar una hoja de cálculo en Google Sheets como base de datos en la nube. Un script en JavaScript (Google Apps Script) funciona como un puente o API. Este script se encarga de recibir los registros que envía la aplicación de escritorio y también atiende las peticiones de consulta que llegan cuando alguien escanea un código QR desde la web de verificación.

### 3. El verificador web (HTML5 y JavaScript)
Es la cara pública para los usuarios finales. Cuando alguien escanea el código QR de un documento físico o digital, se abre una página web estática optimizada para dispositivos móviles (lista para hospedarse gratis en GitHub Pages). Esta web lee un token único de la URL y le pregunta al script en la nube si la constancia es auténtica, mostrando el resultado de forma limpia y transparente en segundos.

---

## Seguridad y prevención de falsificaciones

Para asegurar que las constancias no sean alteradas ni recreadas de forma fraudulenta, el sistema cuenta con medidas de seguridad discretas pero efectivas:

* **Firma única con sal secreta (SHA-256):** Al momento de crear el documento, se combinan los datos clave del solicitante con una palabra clave privada (`SALT`). Con esto se genera un hash único e imposible de falsificar de forma independiente.
* **Validación segura del lado del servidor:** La página web nunca guarda los datos privados ni la clave secreta. Toda la validación matemática se realiza dentro de Google Apps Script en la nube, previniendo que un tercero malintencionado intente generar códigos válidos por su cuenta.
* **Políticas de control y privacidad:** Para proteger la privacidad, las constancias caducan de forma automática a los 90 días. Adicionalmente, el sistema limita la cantidad de solicitudes que un mismo dispositivo puede hacer por minuto, guardando un registro de auditoría con detalles técnicos de cada escaneo para prevenir abusos o raspado de datos.

---

## Tecnologías utilizadas

* **Aplicación de Escritorio:** Python 3.10 o superior, CustomTkinter para la interfaz gráfica, openpyxl para el manejo del archivo Excel local, qrcode y Pillow para la generación y maquetación de la imagen del código QR.
* **Backend y Nube:** Google Apps Script con JavaScript moderno (ES6) para crear la lógica de la API de base de datos sin servidor.
* **Frontend Web:** HTML5, CSS vanilla con efectos modernos de transparencia (estilo Glassmorphism), y JavaScript puro con APIs de autenticidad en el navegador.

---

## Guía de configuración paso a paso

Poner en marcha este proyecto en tu propio entorno es muy sencillo. Solo debes seguir estos tres pasos:

### Paso 1: Configurar Google Sheets y Apps Script
1. Crea una nueva hoja de cálculo en tu cuenta de Google Drive y cambia el nombre de la primera pestaña a `Constancias`.
2. Dirígete a **Extensiones > Apps Script** en el menú superior.
3. Sustituye el editor de código con el contenido de [`PASO_1_google_apps_script.js`](file:///home/rileystrauss/Desktop/Sistema%20de%20constancias%20v5/ARCHIVOS%20DE%20IMPLEMENTACI%C3%93N/PASO_1_google_apps_script.js).
4. Reemplaza `SHEET_ID` con la clave larga que aparece en la barra de direcciones de tu navegador y define una frase secreta fuerte en la constante `SALT`.
5. Haz clic en **Implementar > Nueva implementación**. Selecciona **Aplicación web**, configúrala para ejecutarse bajo tu cuenta y pon la opción de acceso en **Cualquiera**. Copia la URL que te proporciona al finalizar.

### Paso 2: Configurar el cliente de escritorio
1. Abre el archivo de configuración [`config.py`](file:///home/rileystrauss/Desktop/Sistema%20de%20constancias%20v5/config.py).
2. Edita los valores para adecuarlos a tu entorno:
   * En `PASS_MAESTRA`, escribe la misma frase secreta (`SALT`) que usaste en el paso anterior.
   * En `APPS_SCRIPT_URL`, pega la dirección que copiaste al implementar tu Apps Script.
   * En `DOMINIO_INSTITUCIONAL`, coloca la dirección pública donde hospedarás tu validador web (por ejemplo, `https://tu-usuario.github.io/tu-repositorio`).

### Paso 3: Configurar el verificador web
1. Abre el archivo [`index.html`](file:///home/rileystrauss/Desktop/Sistema%20de%20constancias%20v5/ARCHIVOS%20DE%20IMPLEMENTACI%C3%93N/index.html).
2. Busca la línea correspondiente a `APPS_SCRIPT_URL` y actualízala con el enlace de tu Apps Script.
3. Sube el archivo a tu repositorio de GitHub y activa **GitHub Pages** en la configuración para que la página sea accesible de forma pública.

---

## 💻 Ejecución y pruebas locales

1. Comienza instalando las dependencias del archivo `requirements.txt`:
   ```bash
   pip install -r requirements.txt
   ```
2. Inicia la aplicación gráfica en tu computadora:
   ```bash
   python generacion_constancia.py
   ```
3. Rellena los campos con datos ficticios y presiona **Generar Constancia**.
4. Abre la carpeta `Constancias_Generadas/` para ver el archivo Word creado con su código QR, y revisa el archivo de Excel `Registro de constancias 2026.xlsx` para validar el guardado local del trámite.

---

## Créditos e Integridad

* **Autor:** [ Angel Escobar / Aehorus ](https://www.linkedin.com/in/aehorus)
* **Licencia:** MIT - Libre para uso educativo, portafolio y desarrollo técnico.
