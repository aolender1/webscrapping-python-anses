#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Script para hacer web scraping en la página de ANSES
Consulta de obra social por CUIT/DNI
"""

import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
import time
import os
from datetime import datetime

# Configuración
# EXCEL_FILE = "listado.xlsx"  # Ya no es necesario, se selecciona automáticamente
URL_ANSES = "https://servicioswww.anses.gob.ar/ooss2/ConsultaDoc.aspx"
DEBUG_MODE = True  # Cambiar a False para desactivar capturas y logs detallados
DEBUG_FOLDER = "debug_logs"

# Crear carpeta de debug si no existe
if DEBUG_MODE and not os.path.exists(DEBUG_FOLDER):
    os.makedirs(DEBUG_FOLDER)

def leer_archivo_excel(archivo):
    """
    Lee el archivo Excel con los datos de las personas
    Lee las columnas A, B y C independientemente de sus nombres:
    - Columna A (0): Nombre Completo
    - Columna B (1): CUIT o DNI
    - Columna C (2): Código Obra Social
    """
    try:
        # Leer el archivo Excel
        df = pd.read_excel(archivo)

        print(f"✓ Archivo Excel leído correctamente")
        print(f"  Total de registros: {len(df)}")
        print(f"  Columnas encontradas: {list(df.columns)}")

        # Verificar que el archivo tenga al menos 3 columnas
        if len(df.columns) < 3:
            print(f"✗ Error: El archivo debe tener al menos 3 columnas (A, B, C)")
            print(f"  Columnas encontradas: {len(df.columns)}")
            return None

        # Obtener los nombres originales de las columnas A, B, C
        nombre_col_a = df.columns[0]
        nombre_col_b = df.columns[1]
        nombre_col_c = df.columns[2]

        print(f"\n  [INFO] Leyendo columnas por posición:")
        print(f"    Columna A → '{nombre_col_a}' (se usará como NOMBRE)")
        print(f"    Columna B → '{nombre_col_b}' (se usará como CUIT/DNI)")
        print(f"    Columna C → '{nombre_col_c}' (se usará como CÓDIGO OBRA SOCIAL)")

        # Crear un nuevo DataFrame solo con las 3 primeras columnas
        # y renombrarlas a nombres estándar
        df_nuevo = pd.DataFrame({
            'nombre': df.iloc[:, 0],           # Columna A
            'cuit_dni': df.iloc[:, 1],         # Columna B
            'codigo_obra_social': df.iloc[:, 2]  # Columna C
        })

        # Mostrar algunos valores de ejemplo (primeras 3 filas)
        if len(df_nuevo) > 0:
            print("\n  [INFO] Primeras filas del archivo:")
            max_rows = min(3, len(df_nuevo))
            for i in range(max_rows):
                nombre = df_nuevo['nombre'].iloc[i] if not pd.isna(df_nuevo['nombre'].iloc[i]) else "N/A"
                cuit = df_nuevo['cuit_dni'].iloc[i] if not pd.isna(df_nuevo['cuit_dni'].iloc[i]) else "N/A"
                codigo = df_nuevo['codigo_obra_social'].iloc[i] if not pd.isna(df_nuevo['codigo_obra_social'].iloc[i]) else "N/A"
                print(f"    Fila {i+1}: Nombre={nombre}, CUIT/DNI={cuit}, Código={codigo}")

        # Estadísticas de CUIT/DNI
        serie_cuit = df_nuevo['cuit_dni'].dropna().astype(str)
        if len(serie_cuit) > 0:
            print(f"\n  [INFO] Estadísticas CUIT/DNI:")
            print(f"    Total de registros con CUIT/DNI: {len(serie_cuit)}")
            print(f"    Valores únicos: {serie_cuit.nunique()}")

        print(f"\n  ✓ Columnas estandarizadas correctamente")
        print(f"    - 'nombre': {len(df_nuevo['nombre'].dropna())} registros con valor")
        print(f"    - 'cuit_dni': {len(df_nuevo['cuit_dni'].dropna())} registros con valor")
        print(f"    - 'codigo_obra_social': {len(df_nuevo['codigo_obra_social'].dropna())} registros con valor")

        return df_nuevo

    except FileNotFoundError:
        print(f"✗ Error: No se encontró el archivo '{archivo}'")
        return None
    except Exception as e:
        print(f"✗ Error al leer el archivo Excel: {e}")
        import traceback
        traceback.print_exc()
        return None

def configurar_navegador():
    """
    Configura las opciones del navegador Chrome
    """
    chrome_options = Options()
    #chrome_options.add_argument('--headless')  # Descomentar para ejecutar sin ventana
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--start-maximized')
    chrome_options.add_argument('--disable-blink-features=AutomationControlled')

    # Para evitar la detección de automatización
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option('useAutomationExtension', False)

    return chrome_options

def consultar_datos_anses(driver, cuit_dni, registro_num=0):
    """
    Realiza la consulta en ANSES para un CUIT/DNI específico
    Replica la lógica exacta de test_single.py que funciona correctamente
    """
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    try:
        # 1. Acceder a la página (igual que test_single.py)
        print(f"  → Accediendo a la página...")
        driver.get(URL_ANSES)
        time.sleep(3)  # Tiempo de espera igual que test_single.py

        if DEBUG_MODE:
            screenshot_path = os.path.join(DEBUG_FOLDER, f"registro_{registro_num}_{timestamp}_01_inicial.png")
            driver.save_screenshot(screenshot_path)

        # 2. Buscar el campo de CUIT/DNI (igual que test_single.py)
        print(f"  → Buscando campo de CUIT/DNI...")
        input_doc = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "ContentPlaceHolder1_txtDoc"))
        )
        print(f"  ✓ Campo encontrado")

        # 3. Buscar el botón CONTINUAR (igual que test_single.py)
        boton_continuar = driver.find_element(By.ID, "ContentPlaceHolder1_Button1")
        print(f"  ✓ Botón encontrado")

        # 4. Ingresar CUIT/DNI (igual que test_single.py)
        print(f"  → Ingresando CUIT/DNI: {cuit_dni}")
        input_doc.clear()
        input_doc.send_keys(str(cuit_dni))
        time.sleep(1)  # Tiempo de espera igual que test_single.py

        if DEBUG_MODE:
            screenshot_path = os.path.join(DEBUG_FOLDER, f"registro_{registro_num}_{timestamp}_02_cuit_ingresado.png")
            driver.save_screenshot(screenshot_path)

        # 5. Hacer click en CONTINUAR (igual que test_single.py)
        print(f"  → Click en CONTINUAR")
        boton_continuar.click()
        time.sleep(3)  # Tiempo de espera igual que test_single.py

        if DEBUG_MODE:
            screenshot_path = os.path.join(DEBUG_FOLDER, f"registro_{registro_num}_{timestamp}_03_despues_click.png")
            driver.save_screenshot(screenshot_path)

        # 6. Verificar si hay mensaje de error primero (NUEVO)
        print(f"  → Verificando resultado...")
        try:
            mensaje_error = driver.find_element(By.ID, "ContentPlaceHolder1_MessageLabel")
            if mensaje_error.is_displayed():
                texto_error = mensaje_error.text.strip()
                print(f"  ⚠ Mensaje de ANSES: {texto_error}")

                if DEBUG_MODE:
                    screenshot_path = os.path.join(DEBUG_FOLDER, f"registro_{registro_num}_{timestamp}_sin_resultados.png")
                    driver.save_screenshot(screenshot_path)

                return {
                    'success': False,
                    'nombre': None,
                    'codigos_obra_social': [],
                    'error': texto_error
                }
        except:
            # No hay mensaje de error, continuar normalmente
            pass

        # 7. Esperar el panel de detalles (igual que test_single.py)
        print(f"  → Esperando panel de detalles...")
        panel = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "ContentPlaceHolder1_PanDetalle"))
        )
        print(f"  ✓ Panel de detalles encontrado")

        if DEBUG_MODE:
            screenshot_path = os.path.join(DEBUG_FOLDER, f"registro_{registro_num}_{timestamp}_04_panel.png")
            driver.save_screenshot(screenshot_path)

        # 7. Extraer el nombre (igual que test_single.py)
        nombre_element = driver.find_element(By.ID, "ContentPlaceHolder1_lblNombre")
        nombre = nombre_element.text.strip()
        print(f"  ✓ Nombre: {nombre}")

        # 8. Extraer la tabla de obras sociales (igual que test_single.py)
        codigos_obra_social = []
        tabla = driver.find_element(By.ID, "ContentPlaceHolder1_DGOOSS")
        filas = tabla.find_elements(By.TAG_NAME, "tr")
        print(f"  ✓ Tabla con {len(filas)} filas encontrada")

        # Recorrer todas las filas (igual que test_single.py)
        for i, fila in enumerate(filas):
            celdas = fila.find_elements(By.TAG_NAME, "td")
            if len(celdas) > 0:
                codigo = celdas[0].text.strip()
                descripcion = celdas[1].text.strip() if len(celdas) > 1 else ""

                # Filtrar encabezados y valores vacíos
                if codigo and codigo not in ["Código", ""]:
                    codigos_obra_social.append({
                        'codigo': codigo,
                        'descripcion': descripcion
                    })
                    print(f"  ✓ Código OS: {codigo} - {descripcion}")

        print(f"  ✓ Consulta exitosa!")

        return {
            'success': True,
            'nombre': nombre,
            'codigos_obra_social': codigos_obra_social,
            'error': None
        }

    except Exception as e:
        print(f"  ✗ Error en la consulta: {e}")

        # Captura de pantalla del error
        if DEBUG_MODE:
            try:
                screenshot_path = os.path.join(DEBUG_FOLDER, f"registro_{registro_num}_{timestamp}_ERROR.png")
                driver.save_screenshot(screenshot_path)

                html_path = os.path.join(DEBUG_FOLDER, f"registro_{registro_num}_{timestamp}_ERROR.html")
                with open(html_path, 'w', encoding='utf-8') as f:
                    f.write(driver.page_source)
            except:
                pass

        return {
            'success': False,
            'nombre': None,
            'codigos_obra_social': [],
            'error': str(e)
        }

def verificar_datos(datos_excel, datos_anses):
    """
    Verifica si los datos del Excel coinciden con los de ANSES
    """
    resultado = {
        'nombre_coincide': False,
        'codigo_coincide': False,
        'observaciones': []
    }

    if not datos_anses['success']:
        resultado['observaciones'].append(f"Error en consulta: {datos_anses['error']}")
        return resultado

    # Verificar nombre (comparación flexible)
    nombre_excel = str(datos_excel.get('nombre', '')).strip().upper()
    nombre_anses = datos_anses['nombre'].upper()

    if nombre_excel in nombre_anses or nombre_anses in nombre_excel:
        resultado['nombre_coincide'] = True
        resultado['observaciones'].append("✓ Nombre coincide")
    else:
        resultado['nombre_coincide'] = False
        resultado['observaciones'].append(f"✗ Nombre NO coincide: Excel='{nombre_excel}' vs ANSES='{nombre_anses}'")

    # Verificar código de obra social
    codigo_excel = str(datos_excel.get('codigo_obra_social', '')).strip()
    codigos_anses = [os['codigo'] for os in datos_anses['codigos_obra_social']]

    if codigo_excel in codigos_anses:
        resultado['codigo_coincide'] = True
        resultado['observaciones'].append(f"✓ Código OS coincide: {codigo_excel}")
    else:
        resultado['codigo_coincide'] = False
        resultado['observaciones'].append(f"✗ Código OS NO coincide: Excel='{codigo_excel}' vs ANSES={codigos_anses}")

    return resultado

def seleccionar_archivo_excel():
    """
    Busca archivos Excel en la carpeta actual y permite al usuario elegir uno
    """
    import glob

    # Buscar todos los archivos .xlsx en la carpeta actual
    archivos_excel = glob.glob("*.xlsx")

    # Filtrar archivos temporales de Excel (que empiezan con ~$)
    archivos_excel = [f for f in archivos_excel if not f.startswith('~$')]

    if len(archivos_excel) == 0:
        print("✗ No se encontraron archivos .xlsx en la carpeta actual")
        return None

    if len(archivos_excel) == 1:
        print(f"✓ Se encontró un archivo Excel: {archivos_excel[0]}")
        return archivos_excel[0]

    # Si hay múltiples archivos, mostrar menú
    print("\n" + "="*60)
    print("  SELECCIÓN DE ARCHIVO")
    print("="*60)
    print(f"\nSe encontraron {len(archivos_excel)} archivos Excel:")
    print("\n¿Sobre qué archivo quiere correr el script?\n")

    for i, archivo in enumerate(archivos_excel, 1):
        # Mostrar información del archivo
        try:
            df_temp = pd.read_excel(archivo)
            num_filas = len(df_temp)
            print(f"  {i}. {archivo} ({num_filas} registros)")
        except:
            print(f"  {i}. {archivo}")

    print(f"\n  0. Cancelar")
    print("\n" + "-"*60)

    print("\n" + "="*60)
    print("  SELECCIÓN DE ARCHIVO")
    print("="*60)
    print(f"\nSe encontraron {len(archivos_excel)} archivos Excel:")
    print("\n¿Sobre qué archivo quiere correr el script?\n")

    for i, archivo in enumerate(archivos_excel, 1):
        # Mostrar información del archivo
        try:
            df_temp = pd.read_excel(archivo)
            num_filas = len(df_temp)
            print(f"  {i}. {archivo} ({num_filas} registros)")
        except:
            print(f"  {i}. {archivo}")

    print(f"\n  0. Cancelar")
    print("\n" + "-"*60)

    # Solicitar selección del usuario
    while True:
        try:
            opcion = input("\nIngrese el número de su elección: ").strip()
            opcion_num = int(opcion)

            if opcion_num == 0:
                print("\n✗ Operación cancelada por el usuario")
                return None

            if 1 <= opcion_num <= len(archivos_excel):
                archivo_seleccionado = archivos_excel[opcion_num - 1]
                print(f"\n✓ Archivo seleccionado: {archivo_seleccionado}")
                return archivo_seleccionado
            else:
                print(f"⚠ Por favor ingrese un número entre 0 y {len(archivos_excel)}")
        except ValueError:
            print("⚠ Por favor ingrese un número válido")
        except KeyboardInterrupt:
            print("\n\n✗ Operación cancelada por el usuario")
            return None

def main():
    """
    Función principal
    """
    print("="*60)
    print("  SCRIPT DE WEB SCRAPING - ANSES")
    print("  Consulta de Obra Social")
    print("="*60)

    # 1. Seleccionar archivo Excel
    archivo_excel = seleccionar_archivo_excel()

    if archivo_excel is None:
        print("\n⚠ No se pudo continuar sin un archivo Excel")
        return

    # 2. Leer archivo Excel
    print("\n[1] Leyendo archivo Excel...")
    df = leer_archivo_excel(archivo_excel)

    if df is None:
        print("\n⚠ No se pudo continuar sin el archivo Excel")
        return

    # Mostrar primeras filas como ejemplo
    print("\nPrimeras filas del archivo:")
    print(df.head())

    # 2. Configurar navegador
    print("\n[2] Configurando navegador Chrome...")
    chrome_options = configurar_navegador()

    try:
        driver = webdriver.Chrome(options=chrome_options)
        print("✓ Navegador iniciado correctamente")
    except Exception as e:
        print(f"✗ Error al iniciar el navegador: {e}")
        print("\n⚠ Asegúrate de tener ChromeDriver instalado")
        print("  Puedes instalarlo con: pip install webdriver-manager")
        return

    # Lista para almacenar resultados
    resultados = []

    try:
        # 3. Procesar cada registro del Excel
        print("\n[3] Procesando registros...")
        print("-"*60)

        total_registros = len(df)

        for index, row in df.iterrows():
            print(f"\n[Registro {index + 1}/{total_registros}]")
            print(f"  Nombre Excel: {row.get('nombre', 'N/A')}")
            print(f"  CUIT/DNI: {row.get('cuit_dni', row.get('dni', 'N/A'))}")
            print(f"  Código OS Excel: {row.get('codigo_obra_social', 'N/A')}")

            # Obtener CUIT/DNI del registro (intentar varias columnas posibles)
            cuit_dni = row.get('cuit_dni') or row.get('dni') or row.get('cuit') or row.get('CUIT/DNI')

            if pd.isna(cuit_dni):
                print("  ✗ No se encontró CUIT/DNI en este registro")
                resultados.append({
                    'registro': index + 1,
                    'nombre_excel': row.get('nombre', 'N/A'),
                    'nombre_anses': 'N/A',
                    'cuit_dni': 'N/A',
                    'codigo_excel': 'N/A',
                    'codigos_anses': '',
                    'status': 'ERROR',
                    'observaciones': 'CUIT/DNI no disponible'
                })
                continue

            # Limpiar el CUIT/DNI (quitar guiones, espacios)
            cuit_dni_limpio = str(cuit_dni).replace('-', '').replace(' ', '').strip()

            # Consultar en ANSES (pasando el número de registro para debug)
            datos_anses = consultar_datos_anses(driver, cuit_dni_limpio, index + 1)

            # Verificar datos
            verificacion = verificar_datos(row.to_dict(), datos_anses)

            # Determinar status general
            if datos_anses['success']:
                if verificacion['nombre_coincide'] and verificacion['codigo_coincide']:
                    status = 'OK'
                elif verificacion['nombre_coincide']:
                    status = 'CÓDIGO NO COINCIDE'
                elif verificacion['codigo_coincide']:
                    status = 'NOMBRE NO COINCIDE'
                else:
                    status = 'NO COINCIDE'
            else:
                status = 'ERROR'

            # Guardar resultado
            resultado = {
                'registro': index + 1,
                'nombre_excel': row.get('nombre', 'N/A'),
                'nombre_anses': datos_anses['nombre'] if datos_anses['success'] else 'N/A',
                'cuit_dni': cuit_dni_limpio,
                'codigo_excel': row.get('codigo_obra_social', 'N/A'),
                'codigos_anses': ', '.join([os['codigo'] for os in datos_anses['codigos_obra_social']]),
                'status': status,
                'observaciones': ' | '.join(verificacion['observaciones'])
            }
            resultados.append(resultado)

            # Mostrar resultado
            print(f"\n  STATUS: {status}")
            for obs in verificacion['observaciones']:
                print(f"  {obs}")

            # Pausa entre consultas para no sobrecargar el servidor
            # Usar el mismo tiempo que test_single.py (3 segundos)
            print(f"  ⏸ Esperando antes de la siguiente consulta...")
            time.sleep(3)

        # 4. Generar reporte final
        print("\n" + "="*60)
        print("  REPORTE FINAL")
        print("="*60)

        df_resultados = pd.DataFrame(resultados)

        # Guardar resultados en Excel con nombre basado en el archivo de entrada
        nombre_base = archivo_excel.replace('.xlsx', '')
        archivo_salida = f"resultados_{nombre_base}.xlsx"
        df_resultados.to_excel(archivo_salida, index=False)
        print(f"\n✓ Resultados guardados en: {archivo_salida}")

        # Mostrar resumen
        print("\n📊 RESUMEN:")
        print(f"  Total de registros procesados: {len(resultados)}")

        if len(resultados) > 0:
            status_counts = df_resultados['status'].value_counts()
            for status, count in status_counts.items():
                print(f"  {status}: {count}")

        print("\n📋 Detalles:")
        print(df_resultados.to_string(index=False))

    except KeyboardInterrupt:
        print("\n\n⚠ Proceso interrumpido por el usuario")
    except Exception as e:
        print(f"\n✗ Error durante la ejecución: {e}")
        import traceback
        traceback.print_exc()

    finally:
        # Cerrar navegador
        print("\n[4] Cerrando navegador...")
        driver.quit()
        print("✓ Navegador cerrado")

    print("\n" + "="*60)
    print("  Proceso completado")
    print("  Desarrollado por aolender - Github: https://github.com/aolender1")
    print("="*60)

if __name__ == "__main__":
    main()
