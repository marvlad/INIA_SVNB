# INIA_SVNB · Guía rápida para Windows

## Abrir la aplicación

1. **La primera vez**, haz clic derecho en `app_all_v3.py` y selecciona **Abrir con → Elegir otra aplicación**.
2. Selecciona **Python** y pulsa **Siempre**. Si aparece la casilla **Usar siempre esta aplicación para abrir los archivos .py**, márcala y pulsa **Aceptar**.
3. **En adelante, haz doble clic en `app_all_v3.py`.** La aplicación se abrirá en el navegador. Deja abierta la ventana de Python mientras trabajas.

## Generar un reporte

1. Coloca en la carpeta `input` solo los CSV del lote que vas a procesar. Haz doble clic en `getInputPlease.bat` para actualizar la lista de archivos.
2. Abre `app_all_v3.py` con doble clic, selecciona **Bray** u **Olsen** y pulsa **1. Generate colorimetric reports**. Encontrarás los libros en `output\bray` u `output\olsen`.
3. Si necesitas incorporar el **pH**, indica la carpeta de los registros de pH. Pulsa **2. Update pH database** y después **3. Add pH to generated reports**. Los libros finales se guardan en `final_report\bray` o `final_report\olsen`.

Si vas a repetir un lote, guarda primero una copia de los reportes que hayas editado.

## Solo para instalar en una computadora nueva

Descarga el [proyecto](https://github.com/marvlad/INIA_SVNB) con **Code → Download ZIP** y selecciona **Extraer todo**. Instala [Python para Windows](https://www.python.org/downloads/windows/). Abre PowerShell y ejecuta esta línea una sola vez para instalar los componentes de la aplicación.

```powershell
py -m pip install Flask openpyxl Pillow msoffcrypto-tool
```

Luego sigue los pasos de **Abrir la aplicación**.
