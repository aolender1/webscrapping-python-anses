# 🤖 Web Scraping ANSES - Verificación de Códigos de Obra Social

Script automatizado en Python para consultar y verificar códigos de obra social (CODEM) en la página oficial de ANSES, comparando los resultados con datos almacenados en un archivo Excel.

---

## 📋 Descripción

Este script realiza **web scraping** en la página de consultas de ANSES:
- **URL**: https://servicioswww.anses.gob.ar/ooss2/

### ¿Qué hace el script?

1. **Lee un archivo Excel** con datos de personas (nombre, DNI/CUIT, código de obra social)
2. **Consulta automáticamente** en la página de ANSES cada DNI/CUIT
3. **Extrae** el nombre y los códigos de obra social (CODEM) que ANSES tiene registrados
4. **Compara** los códigos CODEM del Excel con los de ANSES
5. **Genera un reporte** detallado en Excel con los resultados de la verificación

### ¿Para qué sirve?

Este script es útil para:
- ✅ Verificar que los códigos de obra social en tu base de datos coincidan con los registrados en ANSES
- ✅ Detectar discrepancias entre tus registros y los datos oficiales
- ✅ Automatizar la validación masiva de datos de obra social
- ✅ Generar reportes de auditoría

---

## 🔧 Funcionamiento Técnico

### Proceso de Web Scraping

El script utiliza **Selenium** para automatizar un navegador Chrome y realizar las siguientes acciones:

1. **Accede** a la página de ANSES: `https://servicioswww.anses.gob.ar/ooss2/ConsultaDoc.aspx`
2. **Localiza** el campo de entrada de CUIT/DNI (`ContentPlaceHolder1_txtDoc`)
3. **Ingresa** el CUIT/DNI del registro a consultar
4. **Hace clic** en el botón "CONTINUAR" (`ContentPlaceHolder1_Button1`)
5. **Espera** a que cargue el panel de resultados (`ContentPlaceHolder1_PanDetalle`)
6. **Extrae** el nombre completo (`ContentPlaceHolder1_lblNombre`)
7. **Extrae** la tabla de obras sociales (`ContentPlaceHolder1_DGOOSS`)
8. **Parsea** cada fila de la tabla para obtener:
   - Código de obra social (CODEM)
   - Descripción de la obra social
9. **Compara** los datos obtenidos con los del Excel
10. **Genera** observaciones sobre coincidencias o discrepancias

### Manejo de Errores

El script detecta y maneja:
- ❌ CUIT/DNI no encontrados en ANSES (mensaje: "La consulta no arrojó resultados")
- ❌ Errores de conexión o timeout
- ❌ Cambios en la estructura de la página web
- ❌ Registros con datos faltantes en el Excel

### Modo DEBUG

Cuando `DEBUG_MODE = True` (por defecto), el script:
- 📸 Captura pantallas en cada paso del proceso
- 📄 Guarda el HTML de la página en cada paso
- 📝 Genera logs detallados en consola
- 💾 Almacena todo en la carpeta `debug_logs/`

Esto facilita la depuración y permite identificar problemas rápidamente.

---

## 📊 Estructura del Archivo Excel

### Formato Requerido

El script lee **las primeras 3 columnas (A, B, C)** del archivo Excel, independientemente de sus nombres:

| Posición | Contenido | Descripción |
|----------|-----------|-------------|
| **Columna A** | Nombre completo | Apellido y nombre de la persona |
| **Columna B** | CUIT o DNI | Documento de identidad (con o sin guiones) |
| **Columna C** | Código CODEM | Código de obra social (6 dígitos) |

### Ejemplo con Datos Ficticios

**Opción 1: Con nombres de columnas descriptivos**

| Nombre Completo | CUIT/DNI | Código Obra Social |
|-----------------|----------|-------------------|
| GARCIA LOPEZ MARIA ELENA | 27123456789 | 500807 |
| FERNANDEZ RODRIGUEZ JUAN CARLOS | 20987654321 | 500801 |
| MARTINEZ GONZALEZ ANA SOFIA | 27456789123 | 600101 |
| RODRIGUEZ PEREZ CARLOS ALBERTO | 23789456123 | 500807 |

**Opción 2: Con nombres de columnas simples**

| Nombre | DNI | OS |
|--------|-----|-----|
| GARCIA LOPEZ MARIA ELENA | 27-12345678-9 | 500807 |
| FERNANDEZ RODRIGUEZ JUAN CARLOS | 20 98765432 1 | 500801 |
| MARTINEZ GONZALEZ ANA SOFIA | 27456789123 | 600101 |
| RODRIGUEZ PEREZ CARLOS ALBERTO | 23789456123 | 500807 |

**Opción 3: Sin nombres de columnas (solo A, B, C)**

| A | B | C |
|---|---|---|
| GARCIA LOPEZ MARIA ELENA | 27123456789 | 500807 |
| FERNANDEZ RODRIGUEZ JUAN CARLOS | 20987654321 | 500801 |
| MARTINEZ GONZALEZ ANA SOFIA | 27456789123 | 600101 |

### ⚠️ Notas Importantes sobre el Excel

- ✅ El archivo debe tener **mínimo 3 columnas** (A, B, C)
- ✅ Los nombres de las columnas **no importan** (el script lee por posición)
- ✅ Las columnas adicionales (D, E, F, etc.) son **ignoradas**
- ✅ Los CUIT/DNI pueden tener **guiones o espacios** (se limpian automáticamente)
  - Formatos válidos: `27-12345678-9`, `27 12345678 9`, `27123456789`
- ✅ Los códigos CODEM deben ser **numéricos** (generalmente 6 dígitos)
- ❌ Si falta alguna de las 3 primeras columnas, el script mostrará un error

---

## 🚀 Instalación y Configuración

### 1. Requisitos Previos

- **Python 3.x** instalado
- **Google Chrome** instalado
- **ChromeDriver** (se instala automáticamente con webdriver-manager)

### 2. Instalar Dependencias

```bash
pip install pandas openpyxl selenium
```

**Librerías utilizadas:**
- `pandas`: Para leer y escribir archivos Excel
- `openpyxl`: Motor de Excel para pandas
- `selenium`: Para automatización del navegador web

### 3. Verificar Instalación

Ejecuta el script de verificación para comprobar que todo esté configurado correctamente:

```bash
python verificar.py
```

Este script verifica:
- ✅ Librerías instaladas
- ✅ ChromeDriver disponible
- ✅ Archivos Excel en la carpeta
- ✅ Acceso a la página de ANSES

---

## 📖 Modo de Uso

### Uso Básico

#### 1. Preparar el Archivo Excel

Coloca tu archivo Excel (`.xlsx`) en la misma carpeta que el script. Asegúrate de que tenga las 3 columnas requeridas (A, B, C).

#### 2. Ejecutar el Script

```bash
python script.py
```

#### 3. Seleccionar Archivo (si hay múltiples)

Si hay varios archivos Excel en la carpeta, verás un menú:

```
============================================================
  SELECCIÓN DE ARCHIVO
============================================================

Se encontraron 3 archivos Excel:

¿Sobre qué archivo quiere correr el script?

  1. Nomina.xlsx (25 registros)
  2. clientes.xlsx (50 registros)
  3. prueba.xlsx (10 registros)

  0. Cancelar

------------------------------------------------------------

Ingrese el número de su elección: 1
```

**Ingresa el número** del archivo que deseas procesar.

Si solo hay un archivo, se seleccionará automáticamente:

```
✓ Se encontró un archivo Excel: Nomina.xlsx
```

#### 4. Procesamiento Automático

El script procesará cada registro automáticamente:

```
[Registro 1/25]
  Nombre Excel: GARCIA LOPEZ MARIA ELENA
  CUIT/DNI: 27123456789
  Código OS Excel: 500807
  → Accediendo a la página...
  ✓ Campo encontrado
  ✓ Botón encontrado
  → Ingresando CUIT/DNI: 27123456789
  → Click en CONTINUAR
  ✓ Panel de detalles encontrado
  ✓ Nombre: GARCIA LOPEZ, MARIA ELENA
  ✓ Código OS: 500807 - OSDE

  STATUS: OK
  ✓ Nombre coincide
  ✓ Código OS coincide: 500807
  ⏸ Esperando antes de la siguiente consulta...
```

#### 5. Revisar Resultados

Al finalizar, el script genera un archivo Excel con los resultados:

```
✓ Resultados guardados en: resultados_Nomina.xlsx

📊 RESUMEN:
  Total de registros procesados: 25
  OK: 20
  CÓDIGO NO COINCIDE: 3
  ERROR: 2
```

## 📄 Archivo de Resultados

### Nombre del Archivo

El script genera automáticamente un archivo con el formato:

```
resultados_[nombre_archivo_original].xlsx
```

**Ejemplos:**
- `Nomina.xlsx` → `resultados_Nomina.xlsx`
- `clientes_enero.xlsx` → `resultados_clientes_enero.xlsx`
- `prueba.xlsx` → `resultados_prueba.xlsx`

### Columnas del Reporte

| Columna | Descripción | Ejemplo |
|---------|-------------|---------|
| `registro` | Número de fila procesada | 1, 2, 3... |
| `nombre_excel` | Nombre desde el Excel | GARCIA LOPEZ MARIA ELENA |
| `nombre_anses` | Nombre obtenido de ANSES | GARCIA LOPEZ, MARIA ELENA |
| `cuit_dni` | CUIT/DNI consultado | 27123456789 |
| `codigo_excel` | Código CODEM desde el Excel | 500807 |
| `codigos_anses` | Códigos CODEM de ANSES | 500807, 600101 |
| `status` | Estado de la verificación | OK / ERROR / NO COINCIDE |
| `observaciones` | Detalles y mensajes | ✓ Nombre coincide \| ✓ Código OS coincide: 500807 |

### Estados Posibles (STATUS)

| Status | Descripción | Significado |
|--------|-------------|-------------|
| **OK** | ✅ Todo coincide | El nombre y el código CODEM coinciden perfectamente |
| **CÓDIGO NO COINCIDE** | ⚠️ Discrepancia en código | El nombre coincide pero el código CODEM es diferente |
| **NOMBRE NO COINCIDE** | ⚠️ Discrepancia en nombre | El código coincide pero el nombre es diferente |
| **NO COINCIDE** | ❌ Discrepancia total | Ni el nombre ni el código coinciden |
| **ERROR** | ❌ Error en consulta | No se pudo consultar en ANSES o sin resultados |

### Ejemplo de Reporte

```
| registro | nombre_excel              | nombre_anses              | cuit_dni    | codigo_excel | codigos_anses | status              | observaciones                                      |
|----------|---------------------------|---------------------------|-------------|--------------|---------------|---------------------|---------------------------------------------------|
| 1        | GARCIA LOPEZ MARIA ELENA  | GARCIA LOPEZ, MARIA ELENA | 27123456789 | 500807       | 500807        | OK                  | ✓ Nombre coincide \| ✓ Código OS coincide: 500807 |
| 2        | FERNANDEZ JUAN            | FERNANDEZ, JUAN CARLOS    | 20987654321 | 500801       |               | ERROR               | La consulta no arrojó resultados.                  |
| 3        | MARTINEZ ANA              | MARTINEZ, ANA SOFIA       | 27456789123 | 600101       | 500807        | CÓDIGO NO COINCIDE  | ✓ Nombre coincide \| ✗ Código OS NO coincide      |
```

---

## ⚙️ Configuración Avanzada

### Modo DEBUG

**Ubicación:** `script.py` línea 22

```python
DEBUG_MODE = True  # Activado por defecto
```

**Con DEBUG_MODE = True:**
- 📸 Genera capturas de pantalla en cada paso
- 📄 Guarda el HTML de la página
- 📝 Muestra logs detallados en consola
- 💾 Almacena todo en `debug_logs/`

**Con DEBUG_MODE = False:**
- ⚡ Ejecución más rápida
- 💾 No genera archivos de debug
- 📝 Solo muestra información esencial

**Capturas generadas (por registro):**
- `registro_N_TIMESTAMP_01_inicial.png` - Página inicial
- `registro_N_TIMESTAMP_02_cuit_ingresado.png` - CUIT ingresado
- `registro_N_TIMESTAMP_03_despues_click.png` - Después del click
- `registro_N_TIMESTAMP_04_panel.png` - Panel de resultados
- `registro_N_TIMESTAMP_ERROR.png` - Si hay error

### Tiempos de Espera

Si ANSES es lento o hay problemas de conexión, puedes aumentar los tiempos de espera:

**Ubicación:** `script.py`, función `consultar_datos_anses()`

```python
# Después de cargar la página (línea ~130)
time.sleep(3)  # Cambiar a 5 o 7 si es necesario

# Después de ingresar CUIT (línea ~151)
time.sleep(1)  # Cambiar a 2 o 3 si es necesario

# Después del click en CONTINUAR (línea ~160)
time.sleep(3)  # Cambiar a 5 o 7 si es necesario

# Entre consultas en main() (línea ~490)
time.sleep(3)  # Cambiar a 5 o 7 si es necesario
```

**Recomendaciones:**
- 🟢 **3 segundos**: Conexión rápida y estable
- 🟡 **5 segundos**: Conexión normal o servidor lento
- 🔴 **7-10 segundos**: Conexión muy lenta o problemas

### Modo Headless (Sin Ventana)

Para ejecutar el navegador **sin ventana visible** (útil para servidores):

**Ubicación:** `script.py` línea 107

```python
# Descomentar esta línea:
chrome_options.add_argument('--headless')
```

**Ventajas:**
- ⚡ Menor consumo de recursos
- 🖥️ Puede ejecutarse en servidores sin interfaz gráfica
- 🔇 No interrumpe tu trabajo

**Desventajas:**
- 🔍 No puedes ver qué está haciendo el navegador
- 🐛 Más difícil de depurar

---

## ⚠️ Notas Importantes

### 🚦 Uso Responsable

1. **Velocidad**: El script espera 3 segundos entre consultas para no sobrecargar ANSES
2. **Uso Ético**: Este script es para uso educativo/personal
3. **Límite de Consultas**: ANSES puede bloquear si detecta demasiadas consultas
4. **Horarios**: Evita ejecutar en horarios pico (9-11 AM, 2-4 PM)
5. **Lotes**: Si tienes muchos registros, divídelos en varios archivos

### 🔒 Seguridad y Privacidad

1. **Datos Sensibles**: No compartas el Excel con datos personales reales
2. **Capturas de Pantalla**: Las capturas en `debug_logs/` contienen datos personales
3. **Resultados**: El archivo de resultados contiene información sensible
4. **Gitignore**: Asegúrate de no subir archivos Excel a repositorios públicos

### 📝 Datos Ficticios

Los ejemplos en esta documentación utilizan **datos ficticios** que no corresponden a personas reales:
- Nombres inventados
- CUIT/DNI ficticios
- Códigos CODEM de ejemplo

**Nunca uses datos reales en ejemplos o documentación pública.**

---

## 🔄 Flujo Completo del Script

```
1. Inicio del script
   ↓
2. Buscar archivos Excel en la carpeta
   ↓
3. Mostrar menú de selección (si hay múltiples archivos)
   ↓
4. Usuario selecciona archivo
   ↓
5. Leer Excel y detectar columnas A, B, C
   ↓
6. Iniciar navegador Chrome con Selenium
   ↓
7. Para cada registro del Excel:
   │
   ├─→ Acceder a página de ANSES
   ├─→ Ingresar CUIT/DNI en el formulario
   ├─→ Click en botón CONTINUAR
   ├─→ Esperar carga de resultados
   ├─→ Verificar si hay mensaje de error
   │   ├─→ Si hay error: marcar como ERROR
   │   └─→ Si hay resultados:
   │       ├─→ Extraer nombre de ANSES
   │       ├─→ Extraer tabla de obras sociales
   │       ├─→ Parsear códigos CODEM
   │       ├─→ Comparar con datos del Excel
   │       └─→ Generar observaciones
   ├─→ Guardar resultado
   └─→ Esperar 3 segundos (para no sobrecargar ANSES)
   ↓
8. Generar archivo Excel con resultados
   ↓
9. Mostrar resumen en consola
   ↓
10. Cerrar navegador
    ↓
11. Fin del proceso
```

---

## 📝 Licencia

Este proyecto es de código abierto para uso personal y educativo.

**⚠️ Advertencia Legal:**
- Este script es para uso educativo y personal
- Respeta los términos de servicio de ANSES
- No uses este script para fines comerciales sin autorización
- El autor no se hace responsable del uso indebido

---

## 👨‍💻 Autor

**Desarrollado por:** aolender  
**GitHub:** https://github.com/aolender1

---