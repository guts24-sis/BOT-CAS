import os
import re
import time
import unicodedata
from datetime import datetime
import shutil

import pdfplumber
from openpyxl import Workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.options import Options
from selenium.common.exceptions import StaleElementReferenceException
from selenium.webdriver.edge.service import Service
from webdriver_manager.microsoft import EdgeChromiumDriverManager

URL_BASE = "https://tramitacion.lmempleador.gob.cl/login"
MAX_LICENCIAS = 30

# ==================== 1. CONFIGURACIÓN DE EXCEL ====================
ENCABEZADO_WEB = ["Hoja", "Operador", "Folio", "Estado", "RUT", "Nombre", "Fecha de emisión", "Tipo de Licencia", "Días Licencia", "Tipo Reposo", "Estado PDF"]
ENCABEZADO_PDF = ["Folio", "Operador", "RUT Profesional", "Fecha Inicio", "Lugar Reposo"]
ENCABEZADO_RESUMEN = ["Rut Funcionario", "Rut Profesional", "N° de Licencia", "N° de Días", "Tipo de Licencia", "Tipo de Reposo", "Lugar de Reposo", "Fecha de Emisión", "Fecha Inicio de Reposo"]
ENCABEZADO_PRE = ["Folio", "RUT", "DV", "Nombre", "Fecha Inicio de Reposo", "MES", "AÑO"]
ENCABEZADO_LIQ = ["Nombre Funcionario","Nombre RUT Carpeta","RUT","Folio","Mes a Buscar"]

# ==================== 2. FUNCIONES DE LIMPIEZA ====================
def sanitizar_celda(valor: str) -> str:
    if not valor: return ""
    return re.sub(r"['\"\\]", "", str(valor)).strip()

def normalizar_texto(valor: str) -> str:
    valor = valor or ""
    valor = unicodedata.normalize("NFKD", valor)
    valor = "".join(char for char in valor if not unicodedata.combining(char))
    return sanitizar_celda(re.sub(r"\s+", " ", valor)).strip().upper()

def normalizar_rut(rut: str) -> str:
    if not rut: return ""
    rut = re.sub(r"[^0-9Kk]", "", str(rut).upper())
    if len(rut) >= 2:
        rut = rut[:-1] + "-" + rut[-1]
    return rut

# ==================== 3. MÁQUINA DEL TIEMPO DE RRHH ====================
def restar_mes(m: int, a: int, retroceso: int) -> str:
    m_num = m - 1 - retroceso
    a_nuevo = a + (m_num // 12)       
    m_nuevo = (m_num % 12) + 1        
    return f"{m_nuevo:02d}-{a_nuevo}"

def calcular_meses_liquidacion(fecha_inicio: str, tipo_licencia: int) -> list:
    if not fecha_inicio or len(fecha_inicio.split('/')) != 3:
        return ["", "", ""]
    try:
        partes = fecha_inicio.split('/')
        mes = int(partes[1])
        anio = int(partes[2])
        if tipo_licencia == 3: # Maternal
            return [restar_mes(mes, anio, 8), restar_mes(mes, anio, 9), restar_mes(mes, anio, 10)]
        else: # General
            return [restar_mes(mes, anio, 1), restar_mes(mes, anio, 2), restar_mes(mes, anio, 3)]
    except:
        return ["", "", ""]

# ==================== 4. MAPEO DE DATOS ====================
def mapear_tipo_licencia(valor: str) -> int:
    texto = normalizar_texto(valor)
    if "MATERNAL" in texto or "POST NATAL" in texto: return 3
    if "GRAVE NINO" in texto or "MENOR DE 1" in texto: return 4
    if "ACCIDENTE DEL TRABAJO" in texto or "TRAYECTO" in texto: return 5
    if "ENFERMEDAD PROFESIONAL" in texto: return 6
    if "PATOLOGIA DEL EMBARAZO" in texto: return 7
    if "PRORROGA MEDICINA" in texto: return 2
    return 1 

def mapear_tipo_reposo(valor: str) -> int:
    return 2 if "PARCIAL" in normalizar_texto(valor) else 1

def mapear_lugar_reposo(valor: str) -> int:
    texto = normalizar_texto(valor)
    if "HOSPITAL" in texto: return 2
    if "OTRO" in texto: return 3
    return 1 

def parsear_descripcion_web(texto: str) -> dict:
    texto = normalizar_texto(texto)
    dias = re.search(r':\s*(\d+)\s*DIA', texto)
    dias = dias.group(1) if dias else "0"
    
    tipo_reposo = "PARCIAL" if "PARCIAL" in texto else "TOTAL"
    
    fecha_inicio = re.search(r'INICIO REPOSO:\s*([\d-]+)', texto)
    fecha_inicio = fecha_inicio.group(1).replace("-", "/") if fecha_inicio else ""
    
    fecha_emision = re.search(r'FECHA DE EMISION:\s*([\d-]+)', texto)
    fecha_emision = fecha_emision.group(1).replace("-", "/") if fecha_emision else ""

    tipo_licencia = "ENFERMEDAD O ACCIDENTE COMUN"
    tipos_conocidos = [
        "ENFERMEDAD O ACCIDENTE COMUN", "PRORROGA MEDICINA PREVENTIVA", 
        "LICENCIA MATERNAL", "ENFERMEDAD GRAVE NINO", "ACCIDENTE DEL TRABAJO", 
        "ENFERMEDAD PROFESIONAL", "PATOLOGIA DEL EMBARAZO"
    ]
    for t in tipos_conocidos:
        if t in texto:
            tipo_licencia = t
            break

    return {"dias": dias, "tipo_reposo": tipo_reposo, "fecha_inicio": fecha_inicio, "fecha_emision": fecha_emision, "tipo_licencia": tipo_licencia}

# ==================== 5. EXTRACCIÓN INTELIGENTE DE RUT PROFESIONAL ====================
def extraer_rut_profesional_texto(texto: str, rut_funcionario: str) -> str:
    """Busca el RUT del profesional asegurándose de no duplicar el del trabajador."""
    if not texto: return ""
    texto_norm = normalizar_texto(texto)
    rut_func_norm = normalizar_rut(rut_funcionario)
    
    # 1. Intentar buscar intencionalmente bajo la sección del profesional
    for kw in ["IDENTIFICACION DEL PROFESIONAL", "DATOS DEL PROFESIONAL", "ANTECEDENTES DEL PROFESIONAL", "PROFESIONAL"]:
        idx = texto_norm.find(kw)
        if idx != -1:
            subtexto = texto_norm[idx:idx+1000]
            matches = re.findall(r'([0-9][0-9\.\-]+-?[0-9K])', subtexto)
            for m in matches:
                norm = normalizar_rut(m)
                if norm and norm != rut_func_norm:
                    return norm

    # 2. Búsqueda global eliminando de los candidatos el RUT del funcionario
    matches_globales = re.findall(r'([0-9][0-9\.\-]+-?[0-9Kk])', texto.upper())
    for m in matches_globales:
        norm = normalizar_rut(m)
        if norm and norm != rut_func_norm:
            return norm
            
    return ""

# ==================== 6. NAVEGACIÓN, DESCARGA Y MODALES ====================
def crear_driver(carpeta_descarga: str) -> webdriver.Edge:
    options = Options()
    ruta_abs = os.path.abspath(carpeta_descarga)
    options.add_experimental_option("prefs", {
        "download.default_directory": ruta_abs,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "plugins.always_open_pdf_externally": True,
        "profile.default_content_settings.popups": 0,
        "profile.default_content_setting_values.automatic_downloads": 1
    })
    options.add_argument("--start-maximized")
    return webdriver.Edge(options=options)

def esperar_archivo_descargado(carpeta_sesion: str, archivos_antes: set, timeout=10) -> str:
    """Monitorea carpetas del sistema esperando que un archivo PDF termine de escribirse."""
    descargas_win = os.path.join(os.path.expanduser('~'), 'Downloads')
    descargas_lin = os.path.join(os.path.expanduser('~'), 'Descargas')
    archivos_antes_win = set(os.listdir(descargas_win)) if os.path.exists(descargas_win) else set()
    archivos_antes_lin = set(os.listdir(descargas_lin)) if os.path.exists(descargas_lin) else set()
    
    for _ in range(timeout):
        time.sleep(1.5)
        # Buscar en carpeta de sesión
        nuevos = set(os.listdir(carpeta_sesion)) - archivos_antes
        pdfs = [f for f in nuevos if f.lower().endswith('.pdf') and not f.lower().endswith('.crdownload')]
        if pdfs: return os.path.join(carpeta_sesion, pdfs[0])
        
        # Buscar en descargas del sistema (Windows)
        if os.path.exists(descargas_win):
            nuevos_w = set(os.listdir(descargas_win)) - archivos_antes_win
            pdfs_w = [f for f in nuevos_w if f.lower().endswith('.pdf') and not f.lower().endswith('.crdownload')]
            if pdfs_w: return os.path.join(descargas_win, pdfs_w[0])
            
        # Buscar en descargas del sistema (Linux)
        if os.path.exists(descargas_lin):
            nuevos_l = set(os.listdir(descargas_lin)) - archivos_antes_lin
            pdfs_l = [f for f in nuevos_l if f.lower().endswith('.pdf') and not f.lower().endswith('.crdownload')]
            if pdfs_l: return os.path.join(descargas_lin, pdfs_l[0])
    return ""

def cerrar_modal_si_existe(driver: webdriver.Edge):
    for selector in ["//button[contains(text(),'Cerrar')]", "//button[contains(text(),'Volver')]", 
                     "//a[contains(text(),'Cerrar')]", "//span[contains(text(),'×')]", 
                     "//button[@class='close']", "//button[@aria-label='Close']"]:
        try:
            btn = driver.find_element(By.XPATH, selector)
            if btn.is_displayed():
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(1)
                return
        except:
            pass

def descargar_pdf_interactivo(driver: webdriver.Edge, fila_elemento, folio: str, carpeta_sesion: str, rut_funcionario: str) -> tuple[str, str, str]:
    ruta_esperada = os.path.join(carpeta_sesion, f"{folio}.pdf")
    if os.path.exists(ruta_esperada): 
        return ruta_esperada, "Ok", ""

    try:
        botones = fila_elemento.find_elements(By.TAG_NAME, "button") + fila_elemento.find_elements(By.TAG_NAME, "a")
        btn_descarga = None
        for btn in botones:
            if btn.is_displayed():
                texto_combinado = (btn.text + " " + btn.get_attribute("title") + " " + btn.get_attribute("class")).upper()
                if any(x in texto_combinado for x in ["PDF", "DESC", "VER", "PRINT", "DOWNLOAD", "DETALLE", "MOSTRAR"]):
                    btn_descarga = btn
                    break

        if not btn_descarga: 
            return "", "Error", ""

        ventana_principal = driver.current_window_handle
        archivos_antes_sesion = set(os.listdir(carpeta_sesion))
        
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", btn_descarga)
        time.sleep(1)
        driver.execute_script("arguments[0].click();", btn_descarga)
        time.sleep(2) 

        if len(driver.window_handles) > 1:
            nueva_ventana = [w for w in driver.window_handles if w != ventana_principal][0]
            driver.switch_to.window(nueva_ventana)
            time.sleep(2)
            texto_pantalla = driver.find_element(By.TAG_NAME, "body").text
            rut_prof_pantalla = extraer_rut_profesional_texto(texto_pantalla, rut_funcionario)
            
            archivo_descargado = esperar_archivo_descargado(carpeta_sesion, archivos_antes_sesion)
            if archivo_descargado:
                if os.path.exists(ruta_esperada): os.remove(ruta_esperada)
                shutil.move(archivo_descargado, ruta_esperada)
                driver.close()
                driver.switch_to.window(ventana_principal)
                return ruta_esperada, "Ok", rut_prof_pantalla
                
            driver.close()
            driver.switch_to.window(ventana_principal)
            return "", "Ok", rut_prof_pantalla

        texto_pantalla = driver.find_element(By.TAG_NAME, "body").text
        rut_prof_pantalla = extraer_rut_profesional_texto(texto_pantalla, rut_funcionario)
        
        archivo_descargado = esperar_archivo_descargado(carpeta_sesion, archivos_antes_sesion)
        if archivo_descargado:
            if os.path.exists(ruta_esperada): os.remove(ruta_esperada)
            shutil.move(archivo_descargado, ruta_esperada)
            return ruta_esperada, "Ok", rut_prof_pantalla

        cerrar_modal_si_existe(driver)
        
        if rut_prof_pantalla:
            return "", "Ok", rut_prof_pantalla
            
        return "", "No Descargado", ""
    except Exception as e:
        return "", f"Error: {str(e)}", ""

# ==================== 7. LECTURA PDF (pdfplumber) ====================
def extraer_datos_pdf(ruta_pdf: str, rut_funcionario: str) -> dict:      
    rut_profesional = ""
    lugar_reposo = "DOMICILIO"
    if ruta_pdf and os.path.exists(ruta_pdf):
        try:
            with pdfplumber.open(ruta_pdf) as pdf:
                texto_pdf = "\n".join([page.extract_text() or "" for page in pdf.pages])       
                rut_profesional = extraer_rut_profesional_texto(texto_pdf, rut_funcionario)
                
                match_lugar = re.search(r'LUGAR DE REPOSO\s*([1-3])', texto_pdf, re.IGNORECASE)
                if match_lugar:
                    lugar_reposo = "DOMICILIO" if match_lugar.group(1) == "1" else "HOSPITAL" if match_lugar.group(1) == "2" else "OTRO DOMICILIO"
        except Exception:
            pass
    return {"rut_profesional": rut_profesional, "lugar_reposo": lugar_reposo}

# ==================== 8. FLUJO PRINCIPAL COHERENTE ====================
def main():
    fecha_hora = datetime.now().strftime("%d-%m-%Y_%H-%M")
    carpeta_sesion = os.path.join(os.path.expanduser("~"), "Desktop", "Licencias_Medicas", fecha_hora)
    os.makedirs(carpeta_sesion, exist_ok=True)

    driver = crear_driver(carpeta_sesion)
    
    wb_maestro = Workbook()
    ws_web = wb_maestro.active
    ws_web.title = "Datos WEB"
    ws_web.append(ENCABEZADO_WEB)
    
    ws_pdf = wb_maestro.create_sheet(title="Datos PDF")
    ws_pdf.append(ENCABEZADO_PDF)

    ws_cas = wb_maestro.create_sheet(title="RESUMEN")
    ws_cas.append(ENCABEZADO_RESUMEN)

    ws_pre = wb_maestro.create_sheet(title="Pre_Carpetas")
    ws_pre.append(ENCABEZADO_PRE)
    
    ws_liq = wb_maestro.create_sheet(title="Liq_Carpetas")
    ws_liq.append(ENCABEZADO_LIQ)

    wb_cas_upload = Workbook()
    ws_cas_upload_sheet = wb_cas_upload.active
    ws_cas_upload_sheet.title = "RESUMEN"
    ws_cas_upload_sheet.append(ENCABEZADO_RESUMEN)
    
    try:
        driver.get(URL_BASE)
        input("✅ Ingresa tus credenciales y presiona ENTER en la consola para iniciar... ")
    
        print(f"\n📋 Procesando licencias...\n")
        
        processed = 0
        pagina = 1
        seen_folios = set()

        while processed < MAX_LICENCIAS:
            print(f"--- Escaneando Página {pagina} ---")
            time.sleep(3)
            
            # No cambia de página hasta limpiar las filas nuevas de la actual
            while True:
                if processed >= MAX_LICENCIAS: break
                
                filas = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
                fila_a_procesar = None
                folio = ""
                estado = ""
                operador = "MEDIPASS"
                rut_func = ""
                nombre_func = ""
                celda_descripcion_texto = ""

                for fila in filas:
                    try:
                        celdas = fila.find_elements(By.TAG_NAME, "td")
                        if len(celdas) < 5: continue

                        folio_texto = celdas[0].text
                        folio_match = re.search(r'([0-9]+[A-Z0-9-]*)', folio_texto.upper())
                        f = folio_match.group(1) if folio_match else ""
                        
                        if f and f not in seen_folios:
                            fila_a_procesar = fila
                            folio = f
                            estado = normalizar_texto(celdas[1].text)
                            texto_completo_fila = f"{folio_texto} {celdas[3].text} {celdas[4].text}".upper()
                            operador = "MEDIPASS" if "MEDIPASS" in texto_completo_fila else "I-MED"
                            
                            celda_trab = celdas[3].text
                            rut_match = re.search(r'RUN:\s*([\dK.-]+)', celda_trab, re.I)
                            rut_func = normalizar_rut(rut_match.group(1)) if rut_match else ""
                            nombre_func = normalizar_texto(celda_trab.split("RUN:")[0])
                            
                            celda_descripcion_texto = celdas[4].text
                            break
                    except StaleElementReferenceException:
                        continue

                # Si no queda ninguna fila sin procesar en la página actual, rompemos bucle e irá a "Siguiente"
                if not fila_a_procesar:
                    break

                try:
                    datos_web = parsear_descripcion_web(celda_descripcion_texto)
                    
                    ruta_pdf, estado_pdf, rut_prof_pantalla = descargar_pdf_interactivo(driver, fila_a_procesar, folio, carpeta_sesion, rut_func)
                    
                    datos_pdf = extraer_datos_pdf(ruta_pdf, rut_func)
                    
                    rut_profesional_final = datos_pdf["rut_profesional"] or rut_prof_pantalla
                    
                    seen_folios.add(folio)
                    
                    tipo_lic_num = mapear_tipo_licencia(datos_web["tipo_licencia"])
                    try: dias_num = int(datos_web["dias"])
                    except: dias_num = 0

                    ws_web.append([f"Hoja {pagina}", operador, folio, estado, rut_func, nombre_func, datos_web["fecha_emision"], datos_web["tipo_licencia"], dias_num, datos_web["tipo_reposo"], estado_pdf])
                    ws_pdf.append([folio, operador, rut_profesional_final, datos_web["fecha_inicio"], datos_pdf["lugar_reposo"]])
                    
                    fila_cas = [rut_func, rut_profesional_final, folio, dias_num, tipo_lic_num, mapear_tipo_reposo(datos_web["tipo_reposo"]), mapear_lugar_reposo(datos_pdf["lugar_reposo"]), datos_web["fecha_emision"], datos_web["fecha_inicio"]]
                    ws_cas.append(fila_cas)
                    ws_cas_upload_sheet.append(fila_cas)

                    rut_cuerpo = rut_func.split('-')[0] if '-' in rut_func else rut_func
                    rut_dv = rut_func.split('-')[1] if '-' in rut_func else ""
                    mes_pre = ""
                    anio_pre = ""
                    if datos_web["fecha_inicio"]:
                        try: _, mes_pre, anio_pre = datos_web["fecha_inicio"].split('/')
                        except: pass

                    ws_pre.append([folio, rut_cuerpo, rut_dv, nombre_func, datos_web["fecha_inicio"], mes_pre, anio_pre])
                    
                    meses_calculados = calcular_meses_liquidacion(datos_web["fecha_inicio"],tipo_lic_num)
                    nombre_carpeta = (f"{rut_func} - "f"{nombre_func} - "f"LM {folio}")
                    for mes in meses_calculados: 
                        if mes: ws_liq.append([nombre_func, nombre_carpeta, rut_func, folio, mes])

                    processed += 1
                    print(f"{folio} | "f"Op: {operador} | "f"PDF: {estado_pdf}")

                except Exception as e:
                    print(f"⚠️ Error procesando folio {folio}: {e}")
                    seen_folios.add(folio) # Evitar bucles infinitos en errores críticos

            if processed >= MAX_LICENCIAS: break

            try:
                primer_folio_str = ""
                try: primer_folio_str = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")[0].find_elements(By.TAG_NAME, "td")[0].text
                except: pass

                siguiente = False
                for sel in ["//button[contains(text(),'Siguiente')]", "//a[contains(text(),'Siguiente')]", "//li[contains(@class,'next')]/a"]:
                    try:
                        btn = driver.find_element(By.XPATH, sel)
                        if btn.is_displayed():
                            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", btn)
                            time.sleep(1)
                            driver.execute_script("arguments[0].click();", btn)
                            siguiente = True
                            
                            espera = 0
                            while espera < 15:
                                try:
                                    filas = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
                                    if filas:
                                        nuevo_primer_folio = filas[0].find_elements(By.TAG_NAME, "td")[0].text
                                        if nuevo_primer_folio != primer_folio_str and nuevo_primer_folio.strip() != "":
                                            break
                                except: pass
                                time.sleep(1)
                                espera += 1
                            break
                    except: pass
                
                if not siguiente: 
                    print("⚠️ No se encontró botón 'Siguiente'. Fin de registros disponibles.")
                    break
                pagina += 1
            except: 
                break
        
        ruta_maestro = os.path.join(carpeta_sesion,f"Info_Liquidaciones_{fecha_hora}.xlsx")
        ruta_cas = os.path.join(carpeta_sesion,"_Subir a CAS.xlsx")

        wb_maestro.save(ruta_maestro)
        wb_cas_upload.save(ruta_cas)

        print(f"\n🎉 ¡Proceso completado con éxito!")
        print(f"📁 Carpeta creada en:\n{carpeta_sesion}")
        
        os.startfile(carpeta_sesion)

    except Exception as e: 
        print(f"❌ Error crítico en ejecución: {e}")
    finally:
        print("\n✅ El navegador permanecerá abierto.")
        print("✅ La consola permanecerá abierta.")
        print("Para cerrar el BOT presione CTRL + C")

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("\n👋 Cerrando BOT...")

if __name__ == "__main__":
    main()