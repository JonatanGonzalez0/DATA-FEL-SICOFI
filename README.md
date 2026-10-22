# FEL a SICOFI

## Versión 7.0

La velocidad automática admite segundos manuales (0.1 a 3600, punto o coma decimal). Las importaciones sin incidencias abren directamente el primer proceso tras el aviso; los demás quedan en el panel. La agrupación usa únicamente el NIT normalizado y conserva el primer nombre encontrado para ese NIT, aunque los siguientes XML tengan nombres en otro orden. NIT/CUI distintos permanecen separados.

Los resultados se guardan en la carpeta local del usuario `Documents/FEL-A-SICOFI`, independientemente del directorio del ejecutable. Abrir carpeta abre directamente el directorio padre real del archivo, sin argumentos de selección del Explorador que puedan terminar en OneDrive.

Ventas XML selecciona una carpeta y recorre sus subcarpetas (incluyendo `.XML`). Al generar el reporte se abre el archivo y su ubicación. El panel Resultados muestra pestañas Compras/Ventas con los CSV y XLSX existentes, ordenados por fecha, y permite abrir cada archivo o su carpeta.

Los XLSX conservan Unicode, incluidas tildes y ñ. Si una descripción ya contiene `?` o el carácter de reemplazo en el XML original, el reporte conserva ese contenido y avisa del archivo afectado. No se adivinan letras perdidas; hay que corregir o volver a obtener el documento de origen.

Compras importa carpetas en segundo plano con progreso, cancelación y resumen antes de crear procesos. Incidencias permite consultar errores y duplicados durante 30 días. Los identificadores de facturas y las últimas cuentas por cliente/proveedor se conservan independientemente del historial de procesos.

Las sugerencias requieren Enter o Procesar; el modo automático solo comienza al escribir. Olvidar sugerencia elimina la preferencia del proveedor para ese cliente.

Cada exportación usa nombres únicos y publicación atómica por archivo. Si una exportación falla, conserva el proceso y vuelve a exportar del mismo modo para reintentar sus rutas registradas. Un conjunto de CSV no constituye una transacción del sistema de archivos: utiliza el conjunto únicamente después del mensaje de finalización.

La migración guarda `fel_sicofi.db.pre-v7.bak`. Los documentos antiguos sin número DTE requieren reimportar el XML original. El UUID ya no se exporta como número de factura.

Compilación de entrega: `bash compile.sh` desde Git Bash. El script limpia los artefactos temporales bloqueados, compila con PyInstaller, copia el ejecutable a `EJECUTABLES/EXE 7.0` y verifica su SHA-256.

Aplicación de escritorio Windows para convertir documentos FEL a archivos compatibles con SICOFI. El flujo de compras permite revisar cuentas con teclado, pausar y continuar procesos, consultar los últimos 30 días y generar salidas parciales o definitivas.

## Preparar el entorno

Se recomienda Python 3.12. Desde PowerShell, en la carpeta del proyecto:

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
python app.py
```

Tkinter forma parte de la instalación oficial de Python para Windows y no se instala con `pip`.

## Flujo recuperable de compras

1. Selecciona **Compras XML** y elige una carpeta. La aplicación escaneará todos los XML de esa carpeta y sus subcarpetas.
2. Si hay receptores distintos, la aplicación crea un proceso por receptor.
3. Las facturas se agrupan por NIT emisor. La cuenta y el concepto confirmados para un proveedor se proponen en sus siguientes facturas; `Enter` permite confirmarlos inmediatamente.
4. Para cambiar la cuenta solo empieza a escribir: el buscador está vacío, enfocado y no requiere borrar la cuenta propuesta. Las flechas navegan coincidencias y `Ctrl+←` vuelve al documento anterior.
   Al regresar desde otra aplicación, el foco vuelve al buscador y su texto queda seleccionado para que la primera tecla lo reemplace.
5. El modo automático solo se activa después de escribir y cuando queda una coincidencia única. La espera puede configurarse en 0.7, 1.2 o 2 segundos.
6. `Esc` o **Guardar y salir** conserva el avance y genera un CSV parcial.
7. Al revisar el último documento se muestra un resumen y se generan los CSV definitivos.

El estado se guarda después de cada decisión en:

```text
%LOCALAPPDATA%\FEL-A-SICOFI\data\fel_sicofi.db
```

Los procesos pendientes y completados permanecen 30 días. La limpieza del historial no elimina los CSV o Excel exportados en `Documentos\FEL-A-SICOFI`.

## Compilar para Windows

Con el entorno activado se puede usar una de estas dos recetas equivalentes:

```powershell
pyinstaller --noconfirm --clean app.spec
```

o abrir auto-py-to-exe y cargar `config_auto_py_to_exe.json`. Ambas generan un único ejecutable sin consola y utilizan `icono.ico`. El resultado de PyInstaller queda en `dist\FEL-SICOFI.exe`.

En Git Bash, `bash compile.sh` automatiza la limpieza de artefactos temporales, la compilación y la copia verificada a `EJECUTABLES\EXE 7.0\FEL-SICOFI.exe`.

## Pruebas

```powershell
python -m unittest discover -s tests -v
```

Las pruebas cubren lectura XML sin modificación del original, persistencia y reapertura, agrupación por receptor y compatibilidad del encabezado CSV de SICOFI.

Las descripciones extensas de los artículos se ajustan en varias líneas dentro de la tabla de revisión; la tabla incorpora desplazamiento vertical cuando el contenido necesita más altura.

## Descripción General

Este módulo de Python procesa **archivos XML de facturas electrónicas** (FEL) y los convierte en archivos CSV y Excel con el formato necesario para ser importados al sistema **SICOFI**. Soporta facturas de **ventas** y **compras**, automatizando la extracción, transformación y validación de datos.

---

## Características

- **Conversión de Archivos**:
  - Convierte archivos `.xls` a `.xlsx` para garantizar la compatibilidad.
  - Extrae datos relevantes de archivos XML y Excel.
- **Validación de Datos**:
  - Valida la estructura y el contenido de las facturas.
  - Identifica y omite archivos inválidos o incompletos.
- **Formatos de Salida**:
  - Genera archivos CSV listos para ser importados a SICOFI.
  - Crea reportes detallados en Excel para análisis adicional.
- **Interfaz de Usuario**:
  - Interfaz gráfica (GUI) implementada con `Tkinter`.
  - Botones para seleccionar archivos, generar reportes y abrir carpetas.

---

## Requisitos del Sistema

1. **Python 3.8+**
2. Dependencias:
   - `tkinter`
   - `pandas`
   - `openpyxl`
   - `xlrd`
   - `xml.etree.ElementTree`
   - `re`, `os`, `math`

---

## Estructura de Archivos

1. **Entradas**:
   - Archivos XML de facturas electrónicas.
   - Archivos `.xls` o `.xlsx` de datos adicionales.
2. **Salidas**:
   - **CSV**: Carpeta `Documentos/FEL-A-SICOFI/COMPRAS` para compras y `Documentos/FEL-A-SICOFI/VENTAS` para ventas.
   - **Excel**: Archivos detallados con formato profesional.

---

## Funcionalidades Principales

### 1. Procesamiento de Ventas (XML VENTAS a SICOFI)
Extrae información de los archivos XML de ventas, validando los datos y generando:
- Archivo CSV para importación a SICOFI.
- Archivo Excel con un reporte detallado de inventario.

### 2. Procesamiento de Compras (XML COMPRAS a SICOFI)
Procesa archivos XML de compras, mostrando:
- Una ventana previa con detalles de cada factura.
- Opción para aceptar o rechazar la factura antes de incluirla en el archivo final.
- Genera dos archivos:
  - CSV con facturas procesadas.
  - CSV con facturas no procesadas para manejo manual.

### 3. Conversión de Archivos Excel
Convierte archivos `.xls` a `.xlsx`, corrigiendo errores comunes en codificaciones de caracteres.

### 4. Validación de Archivos
Detecta y registra errores en:
- Archivos nulos (sin contenido útil).
- Facturas con problemas de formato descargadas desde SAT.

---

## Uso del Módulo

1. **Inicio**:
   - Ejecuta el script para abrir la aplicación GUI.
   - Selecciona la opción deseada en el menú.

2. **Procesamiento de Ventas**:
   - Haz clic en el botón **XML VENTAS a INVENTARIO**.
   - Selecciona los archivos XML desde la ventana emergente.
   - El módulo generará los archivos CSV y Excel.

3. **Procesamiento de Compras**:
   - Haz clic en el botón **XML COMPRAS a SICOFI**.
   - Selecciona los archivos XML desde la ventana emergente.
   - Se mostrarán los detalles de cada factura para revisión.
   - Al finalizar, los archivos procesados se guardan en la carpeta correspondiente.

4. **Abrir Carpeta de Archivos**:
   - Haz clic en **ABRIR CARPETA ARCHIVOS** para acceder a los archivos generados.

5. **Salir**:
   - Usa el menú **Salir** para cerrar la aplicación.

---

## Directorios de Salida

- **Documentos/FEL-A-SICOFI**:
  - Carpeta raíz para todos los archivos generados.
- **Documentos/FEL-A-SICOFI/COMPRAS**:
  - CSV y log de compras procesadas y no procesadas.
- **Documentos/FEL-A-SICOFI/VENTAS**:
  - CSV y reportes detallados de ventas.

---

## Log de Errores

El módulo genera un archivo log en caso de errores:
- Archivos nulos.
- Archivos descargados incorrectamente del portal SAT.

---

## Créditos

Desarrollado por **Jonatan Gonzalez**. Este módulo simplifica el procesamiento de facturas electrónicas para integrarlas al sistema SICOFI, ahorrando tiempo y reduciendo errores.
