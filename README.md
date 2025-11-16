# ajustCS

`ajustCS` es una herramienta en Python con interfaz gráfica (Tkinter) para:

1. **Ajustar resultados de análisis elementales a cifras significativas**, haciendo coherente el número de decimales de:
   - FM Corr (concentración corregida)
   - Inc Corr (incertidumbre corregida)
   - LD Corr (límite de detección corregido)

2. **Opcionalmente chequear si los resultados están dentro de un rango de trabajo** definido para cada elemento, marcando en un Excel los valores que quedan fuera de rango.

Está pensado para trabajar directamente sobre archivos de resultados en Excel con columnas tipo MultiIndex (muestras × `FM Corr` / `Inc Corr` / `LD Corr`), típicos de resultados multielementales (p.ej. INAA).

---

## Características principales

- Lectura de archivos de resultados en Excel (`.xlsx` / `.xls`) con columnas multinivel:
  - Nivel 0: nombre de la muestra (A1, MC-1, etc.)
  - Nivel 1: `FM Corr`, `Inc Corr`, `LD Corr`
- Limpieza de espacios en nombres de elementos y muestras.
- Ajuste de cifras significativas:
  - La **incertidumbre** (`Inc Corr`) define el número de cifras significativas y decimales.
  - `FM Corr` y `LD Corr` se redondean para ser consistentes con la incertidumbre.
  - Manejo de valores especiales:
    - `ND` para no detectado.
    - Celdas vacías si faltan FM/Inc.
- Chequeo opcional de **rangos de trabajo**:
  - Archivo de rangos con columnas: `Elemento`, `Min μg/g`, `Max μg/g`.
  - Genera un Excel donde:
    - Los resultados fuera de rango quedan **marcados en rojo**.
    - El elemento involucrado queda **resaltado en rosa**.
- Generación automática de archivos de salida:
  - `<nombre_original> rangos.xlsx` (si se activa el chequeo de rangos).
  - `<nombre_original> con ajuste.xlsx` con hojas:
    - `Sin ajustar`
    - `Ajustados` (con cifras significativas aplicadas y resaltado de fuera de rango).

---

## Requisitos

- **Python 3.x**
- Paquetes de Python:
  - `pandas`
  - `numpy`
  - `openpyxl`
  - `tkinter` (viene con la instalación estándar de Python en Windows)
- Sistema operativo: pensado principalmente para **Windows** (usa `os.startfile`, iconos `.ico` y rutas tipo `C:\...`).

Instalación de dependencias principales:

```bash
pip install pandas numpy openpyxl
```

## Estructura de los archivos de entrada

### 1. Archivo de resultados (Excel)

**Formato:** `.xlsx` o `.xls`

- **Índice (columna A):** nombre de elemento / nucleido (p. ej. Na, La, U, etc.).
- **Columnas:** MultiIndex con dos niveles:

| (Muestra 1) | (Muestra 1) | (Muestra 1) | (Muestra 2) | (Muestra 2) | (Muestra 2) | ... |
|-------------|-------------|-------------|-------------|-------------|-------------|-----|
| FM Corr     | Inc Corr    | LD Corr     | FM Corr     | Inc Corr    | LD Corr     | ... |

**Ejemplo mínimo de cabecera conceptual:**

- **Fila 1 (nivel 0):** `A1`, `A1`, `A1`, `MC-1`, `MC-1`, `MC-1`  
- **Fila 2 (nivel 1):** `FM Corr`, `Inc Corr`, `LD Corr`, `FM Corr`, `Inc Corr`, `LD Corr`

**Valores especiales:**

- `ND` se utiliza para _“No Detectado”_.  
- Celdas vacías o `NaN` se dejan en blanco en la salida.

---

### 2. Archivo de rangos (opcional)

**Ruta por defecto:**  
`C:\Yaguarete\Ajuste\ChequeoRango.xlsx`

**Formato:** `.xlsx`  
Debe contener al menos las columnas:

| Elemento | Min μg/g | Max μg/g |
|----------|----------|----------|
| Na       | ...      | ...      |
| La       | ...      | ...      |
| ...      | ...      | ...      |

**El programa realiza:**

- Carga de estos rangos en un diccionario interno.  
- Generación de un reporte de rangos por elemento y muestra.  
- Marcado en rojo de los valores fuera de `[Min, Max]` y agregado de estos casos a una lista para luego resaltarlos también en el archivo **“Ajustados”**.

---

## Uso

### 1. Ejecutar el programa

Desde una terminal / CMD, en la carpeta del script:

```bash
python ajustCS.py
```

(o el nombre del archivo donde pegaste el código).

Aparecerá la ventana principal de **AjusteCs**.

---

## 2. Interfaz gráfica

La ventana contiene:

### a) Selección de archivo de resultados

- Sección: **“Selección de archivo de resultados”**  
- Botón: **“Seleccionar Excel”**  
  - Abre un diálogo para elegir el archivo de resultados.  
- El path seleccionado se muestra en pantalla.


### b) Chequeo de rangos (opcional)

- Check: **“Realizar chequeo de rangos de trabajo”**

**Si está desmarcado:**
- El programa solo ajusta cifras significativas.

**Si está marcado:**
- Se muestran:
  - Campo para ruta del archivo de rangos.
  - Botón **“Archivo de rangos”** para elegir un archivo alternativo.
  - Texto con la lista de elementos del archivo de rangos cargado.

### c) Procesar archivo

Botón: **“Procesar Archivo”**

Acciones:

1. Verifica que se haya seleccionado un archivo de resultados.

2. **Si el chequeo de rangos está activado:**

   - Genera:  
     **`<nombre> rangos.xlsx`** en la misma carpeta que el archivo original.

   - Hoja **Hoja1** con:
     - `Elemento`, `Min μg/g`, `Max μg/g`  
     - Columnas para cada muestra  
     - Valores fuera de rango en **rojo**  
     - Nombre del elemento en **rosa**

   - Devuelve una lista `oor_list` con los valores fuera de rango.

3. **Siempre genera:**

   **`<nombre> con ajuste.xlsx`**, con:

   - Hoja **“Sin ajustar”**  
     Copia del DataFrame original.

   - Hoja **“Ajustados”**, con:
     - FM, Inc y LD ajustados a cifras significativas  
     - Celdas en fuente roja para los valores previamente detectados como fuera de rango.

4. **Apertura automática de archivos:**
   - Si hay chequeo de rangos → se abren **ambos** archivos.
   - Si no → se abre solo **“<nombre> con ajuste.xlsx”**

5. Mensaje de éxito:  
   **“Archivo procesado!”**

6. **Errores:**  
   Si ocurre algún error de lectura, formato o escritura → aparece una ventana con el mensaje correspondiente.

---

## Lógica de ajuste de cifras significativas (resumen)

La lógica central está implementada en las clases:

- `sf_roundoff`  
- `SignificantFigures`  
- `RangeChecker`  
- `ExcelProcessor`

---

### Ajuste de incertidumbre (`Inc Corr`)

**Método:** `sf_roundoff.adjust_inc_to_sig_figs`

Realiza:

- Obtención de la magnitud del número (`log10`)
- Cálculo del número adecuado de decimales (`r_int`)
- Determinación de la magnitud (`r_mag`)

**Reglas:**

- Si la incertidumbre es **< 2** → formato **decimal** (`flag = "dec"`)
- Si la incertidumbre es **≥ 2** → redondeo a **entero** según su orden de magnitud (`flag = "ent"`)

**Devuelve:**

```python
rounded, r_int, r_mag, flag, inc_sig_figs
```

## Ajuste de FM y LD

**Método:** `sf_roundoff.adjust_to_sig_figs`

Este método usa toda la información derivada del ajuste de la incertidumbre para determinar cómo deben representarse **FM Corr** y **LD Corr**.

### Parámetros utilizados:

- `r_int` — número de decimales calculados a partir de la incertidumbre  
- `r_mag` — magnitud de la incertidumbre  
- `flag` — tipo de representación:  
  - `"dec"` → formato decimal  
  - `"ent"` → formato entero con magnitud  
- `sig_figs` — cantidad de cifras significativas resultante

### Reglas de ajuste

- Si `r_mag >= magnitud(FM)` → **ND**  
- Si `flag == "dec"` → se utiliza formato decimal  
- Si `flag == "ent"`:
  - Para números **< 10** → redondeo a entero  
  - Para números **≥ 10** → escalar y redondear según su orden de magnitud  

---

## Ajuste general en `SignificantFigures.adjust_dic`

El método realiza:

1. **Ajuste de la incertidumbre (`Inc Corr`)**  
2. **Ajuste coherente de `FM Corr` y `LD Corr`** usando la info de `Inc Corr`

### Casos especiales

- Si **FM** e **Inc** son ambos `ND` → se intenta ajustar **LD Corr** si es numérico  
- Si falta **FM** o **Inc** → se vacían las tres columnas:  
  - `FM Corr`  
  - `Inc Corr`  
  - `LD Corr`

---

## Personalización

Puedes modificar directamente en el código:

### Archivo de rangos por defecto:

```python
self.range_file = tk.StringVar(value="C:\\Yaguarete\\Ajuste\\ChequeoRango.xlsx")
```

## Textos, mensajes y estilo de Tkinter

Todo puede editarse dentro de la clase **ExcelProcessor**, incluyendo:

- **Títulos de ventanas**
- **Textos de botones**
- **Mensajes emergentes**
- **Iconos y tamaños**
- **Layout del formulario**
- **Fuente, padding y distribución de widgets**
- **Rutas predefinidas y configuraciones iniciales**

En general, cualquier detalle visual o textual mostrado en la interfaz puede modificarse dentro de los métodos:

- `__init__()`
- `create_widgets()`
- `create_file_selection_frame()`
- `create_range_control_frame()`

---

## Limitaciones conocidas

- El archivo de entrada debe respetar el formato **MultiIndex**.  
  Cambios en las columnas o en sus nombres (`FM Corr`, `Inc Corr`, `LD Corr`) pueden provocar fallos.

- Está diseñado para valores numéricos en **µg/g**, típicos de análisis multielementales.

- Utiliza `os.startfile`, por lo que la apertura automática de archivos está pensada principalmente para **Windows**.

- La estructura del Excel de rangos debe ser exactamente:  
  `Elemento | Min μg/g | Max μg/g`  
  para que el chequeo funcione correctamente.
