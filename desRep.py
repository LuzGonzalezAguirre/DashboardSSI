"""
Plex OEE Report Downloader - Versión Microsoft Edge
Descarga el reporte OEE usando Edge en lugar de Chrome
"""

import streamlit as st
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.edge.options import Options
from selenium.webdriver.edge.service import Service
import time
import os
import json
from datetime import datetime, timedelta, date
from oee_calculations import (
    calculate_oee_metrics, 
    calculate_oee_with_reverse_engineering,
    create_oee_summary_report
)

# ==========================================
# CONFIGURACIÓN DE PÁGINA
# ==========================================
st.set_page_config(
    page_title="Plex OEE Report Downloader",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Plex OEE Report Downloader")
st.caption("Reports > Production Tracking > Production Tracking > OEE Report")
st.info("🌐 Usando Microsoft Edge + IAM Retry Logic")

# ==========================================
# CARGAR CREDENCIALES DESDE JSON
# ==========================================

def load_credentials(config_file='plex_credentials.json') -> dict:
    """
    Carga credenciales desde archivo JSON
    Si no existe, retorna valores por defecto
    """
    try:
        if os.path.exists(config_file):
            with open(config_file, 'r', encoding='utf-8') as f:
                config = json.load(f)
            return config
        else:
            st.warning(f"⚠️ Archivo {config_file} no encontrado. Usando valores por defecto.")
            return {
                "username": "",
                "password": "",
                "company_code": "306713",
                "workcenters": [
                    "HM Empaque",
                    "HM Ensamble de Servicio",
                    "HM Ensamble Final",
                    "HM Ensamble Frontal 2"
                ]
            }
    except Exception as e:
        st.error(f"❌ Error cargando credenciales: {e}")
        # Retornar dict vacío en vez de None
        return {
            "username": "",
            "password": "",
            "company_code": "306713",
            "workcenters": []
        }

# Cargar credenciales al inicio
CREDENTIALS: dict = load_credentials()

# ==========================================
# FUNCIÓN PRINCIPAL DE DESCARGA
# ==========================================

def download_oee_report(username: str, password: str, company_code: str, 
                        start_date: str, end_date: str, 
                        workcenter: str | None = None) -> pd.DataFrame | None:
    """
    Descargar OEE Report desde Plex usando Microsoft Edge
    """
    
    download_dir = os.path.abspath('./plex_downloads')
    os.makedirs(download_dir, exist_ok=True)
    
    # Limpiar archivos CSV viejos antes de descargar
    for f in os.listdir(download_dir):
        if f.endswith('.csv') or f.endswith('.xlsx') or f.endswith('.xls'):
            try:
                os.remove(os.path.join(download_dir, f))
            except:
                pass
    
    # Configurar Edge
    edge_options = Options()
    
    # Configurar preferencias de descarga
    prefs = {
        'download.default_directory': download_dir,
        'download.prompt_for_download': False,
        'download.directory_upgrade': True,
        'safebrowsing.enabled': True
    }
    edge_options.add_experimental_option('prefs', prefs)
    edge_options.add_argument('--disable-blink-features=AutomationControlled')
    
    # OPTIMIZACIÓN: Modo headless (más rápido, sin ventana)
    # Descomenta las siguientes líneas para ejecutar SIN ver el navegador:
    # edge_options.add_argument('--headless')
    # edge_options.add_argument('--disable-gpu')
    # edge_options.add_argument('--no-sandbox')
    
    driver = None
    
    try:
        # ==========================================
        # PASO 1: Iniciar Edge
        # ==========================================
        st.info("🌐 Iniciando Microsoft Edge...")
        
        try:
            driver = webdriver.Edge(options=edge_options)
            st.success("✅ Microsoft Edge iniciado correctamente")
        except Exception as e1:
            st.warning(f"Método 1 falló: {str(e1)}")
            st.info("Intentando método alternativo...")
            
            try:
                from selenium.webdriver.edge.service import Service as EdgeService
                from webdriver_manager.microsoft import EdgeChromiumDriverManager
                
                service = EdgeService(EdgeChromiumDriverManager().install())
                driver = webdriver.Edge(service=service, options=edge_options)
                st.success("✅ Edge iniciado con EdgeChromiumDriverManager")
            except Exception as e2:
                st.error(f"❌ Error al iniciar Edge: {e2}")
                raise
        
        driver.maximize_window()
        wait = WebDriverWait(driver, 60)
        
        # ==========================================
        # PASO 2: Manejar Single Sign On (SSO)
        # ==========================================
        st.info("🔗 Conectando a Plex...")
        driver.get('https://cloud.plex.com')
        
        st.info("⏳ Esperando que cargue la página...")
        time.sleep(3)  # Reducido de 5 a 3
        
        st.info("🔍 Verificando tipo de login...")
        
        try:
            iam_button = driver.find_element(By.XPATH, "//button[contains(text(), 'IAM Login')] | //input[@value='IAM Login'] | //a[contains(text(), 'IAM Login')]")
            st.info("📋 Detectada página de Single Sign On")
            st.info("👆 Haciendo click en 'IAM Login'...")
            iam_button.click()
            time.sleep(2)  # Reducido de 3 a 2
            st.success("✅ Click en IAM Login realizado")
        except:
            st.info("ℹ️ No se detectó SSO - continuando con login directo")
        
        # ==========================================
        # PASO 3: Login Tradicional
        # ==========================================
        st.info("🔐 Buscando campos de login...")
        
        try:
            wait.until(EC.presence_of_element_located((By.ID, 'txtUserName')))
            st.success("✅ Campos de login encontrados")
        except:
            st.warning("ID 'txtUserName' no encontrado, intentando XPath...")
            try:
                wait.until(EC.presence_of_element_located((By.XPATH, "//input[@type='text' or @type='email']")))
                st.success("✅ Campo de usuario encontrado por XPath")
            except:
                st.error(f"❌ No se encontró página de login")
                raise
        
        st.info("✍️ Llenando formulario de login...")
        
        # USUARIO
        try:
            username_field = driver.find_element(By.ID, 'txtUserName')
            username_field.clear()
            username_field.send_keys(username)
        except:
            username_field = driver.find_element(By.XPATH, "//input[@type='text' or @type='email']")
            username_field.clear()
            username_field.send_keys(username)
        
        time.sleep(0.5)  # Reducido de 1 a 0.5
        
        # NEXT
        try:
            next_button = driver.find_element(By.XPATH, "//button[contains(text(), 'Next')] | //input[@value='Next']")
            next_button.click()
        except:
            try:
                next_button = driver.find_element(By.XPATH, "//button[@type='submit' and not(contains(text(), 'Back'))]")
                next_button.click()
            except:
                st.warning("⚠️ No se encontró botón 'Next', intentando continuar...")
        
        st.info("⏳ Esperando página de contraseña...")
        time.sleep(2)  # Reducido de 3 a 2
        
        # CONTRASEÑA
        st.info("🔐 Ingresando contraseña...")
        try:
            password_field = wait.until(EC.presence_of_element_located((By.ID, 'txtPassword')))
            password_field.clear()
            password_field.send_keys(password)
        except:
            try:
                password_field = wait.until(EC.presence_of_element_located((By.XPATH, "//input[@type='password']")))
                password_field.clear()
                password_field.send_keys(password)
            except:
                st.error("❌ No se encontró campo de contraseña")
                raise
        
        time.sleep(0.5)  # Reducido de 1 a 0.5
        
        # SIGN IN
        st.info("🔑 Haciendo click en 'Sign in'...")
        try:
            signin_button = driver.find_element(By.XPATH, "//button[contains(text(), 'Sign in')] | //input[@value='Sign in']")
            signin_button.click()
        except:
            try:
                signin_button = driver.find_element(By.ID, 'btnLogin')
                signin_button.click()
            except:
                try:
                    signin_button = driver.find_element(By.XPATH, "//button[@type='submit'] | //input[@type='submit']")
                    signin_button.click()
                except:
                    password_field.send_keys(Keys.ENTER)
        
        st.info("⏳ Procesando Login...")
        time.sleep(3)  # Reducido de 5 a 3

        # ==========================================
        # NUEVA LÓGICA SOLICITADA: RE-INTENTO IAM
        # ==========================================
        st.warning("🔄 Verificando si nos regresó al inicio...")
        
        try:
            # Buscamos si el botón IAM Login aparece DE NUEVO
            iam_retry = driver.find_elements(By.XPATH, "//button[contains(text(), 'IAM Login')] | //input[@value='IAM Login']")
            
            if len(iam_retry) > 0 and iam_retry[0].is_displayed():
                st.error("⚠️ El sistema nos regresó al Login. Probando click en 'IAM Login' de nuevo...")
                
                # Click en IAM otra vez
                iam_retry[0].click()
                
                st.info("⏳ Esperando acceso (2do intento)...")
                time.sleep(5)
                st.success("✅ Segundo click en IAM realizado")
            else:
                st.success("✅ No se detectó retorno al inicio. Parece que entramos.")
        except Exception as e:
            st.info(f"Pasando validación extra: {e}")

        # ==========================================
        # PASO 3: Navegar a Reports
        # ==========================================
        st.info("📊 Navegando a Reports...")
        
        try:
            reports_menu = wait.until(
                EC.element_to_be_clickable((By.LINK_TEXT, 'Reports'))
            )
            reports_menu.click()
        except:
            try:
                reports_menu = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'Reports')]"))
                )
                reports_menu.click()
            except:
                # Si falla el menú clásico, intentar Smart Search como fallback
                st.warning("Menú 'Reports' no encontrado. Intentando Smart Search...")
                search_box = driver.find_element(By.ID, "txtSmartSearch")
                search_box.clear()
                search_box.send_keys("OEE Report")
                search_box.send_keys(Keys.ENTER)
        
        time.sleep(2)  # Reducido de 3 a 2
        
        # ==========================================
        # PASO 4: Production Tracking
        # ==========================================
        st.info("🔍 Navegando a Production Tracking...")
        
        try:
            prod_tracking = wait.until(
                EC.element_to_be_clickable((By.LINK_TEXT, 'Production Tracking'))
            )
            prod_tracking.click()
            time.sleep(1)  # Reducido de 2 a 1
        except:
            pass # Puede que Smart Search ya nos haya llevado
        
        # Segundo nivel si es necesario
        try:
            prod_trackings = driver.find_elements(By.LINK_TEXT, 'Production Tracking')
            if len(prod_trackings) > 1:
                prod_trackings[1].click()
                time.sleep(1)  # Reducido de 2 a 1
        except:
            pass

        # ==========================================
        # PASO 5: OEE Report
        # ==========================================
        st.info("📋 Abriendo OEE Report...")
        
        try:
            oee_link = wait.until(
                EC.element_to_be_clickable((By.LINK_TEXT, 'OEE Report'))
            )
            oee_link.click()
            time.sleep(2)  # Reducido de 4 a 2
        except:
            pass # Si usamos Smart Search, ya estamos aquí
            
        st.success("✅ OEE Report abierto")
        
        # ==========================================
        # PASO 6: Configurar FILTROS
        # ==========================================
        st.info("⚙️ Configurando filtros...")
        time.sleep(2)  # Reducido de 3 a 2
        
        # IFRAME CHECK (Plex a veces usa iframes)
        frames = driver.find_elements(By.TAG_NAME, "iframe")
        if frames:
            try:
                driver.switch_to.frame(frames[0])
            except:
                pass

        # FECHA
        st.info(f"📅 Fecha: {start_date} - {end_date}")
        
        try:
            date_input = driver.find_element(By.XPATH, "//input[contains(@value, '-')]")
        except:
            try:
                date_input = driver.find_element(By.XPATH, "//input[@type='text' and contains(@value, '/')]")
            except:
                try:
                    date_input = driver.find_element(By.XPATH, "(//input[@type='text'])[1]")
                except:
                    # Último recurso: buscar por ID común de fecha
                    date_input = driver.find_element(By.XPATH, "//input[contains(@id, 'Date') or contains(@name, 'Date')]")
        
        # IMPORTANTE: Hacer scroll al elemento para que sea visible
        st.info("📜 Haciendo scroll al campo de fecha...")
        driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", date_input)
        time.sleep(1)
        
        # Click usando JavaScript si el click normal falla
        try:
            date_input.click()
            st.info("✅ Click normal en fecha")
        except:
            st.warning("Click normal falló, usando JavaScript...")
            driver.execute_script("arguments[0].click();", date_input)
            st.info("✅ Click con JavaScript en fecha")
        
        time.sleep(0.5)
        date_input.clear()
        time.sleep(0.5)
        
        date_range_str = f"{start_date} - {end_date}"
        date_input.send_keys(date_range_str)
        time.sleep(1)
        
        # CERRAR el calendario haciendo click en OK
        st.info("📅 Cerrando calendario...")
        try:
            # Buscar el botón OK del calendario (visible en el screenshot)
            ok_button = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[text()='Ok' or text()='OK']")))
            ok_button.click()
            st.success("✅ Click en OK del calendario")
            time.sleep(1)  # Reducido de 2 a 1
        except Exception as e:
            st.warning(f"No se encontró botón OK: {e}")
            # Alternativa: presionar ESC
            date_input.send_keys(Keys.ESCAPE)
            time.sleep(1)
            st.info("✅ Presionado ESC para cerrar calendario")
        
        # Verificar que se cerró tomando screenshot
        check_path = os.path.join(download_dir, 'after_close_calendar.png')
        driver.save_screenshot(check_path)
        st.info("📸 Screenshot después de cerrar calendario: after_close_calendar.png")
        
        # ==========================================
        # PASO 6.5: Configurar WORKCENTER (si se especifica)
        # ==========================================
        if workcenter:
            st.info(f"🏭 Configurando Workcenter: {workcenter}")
            
            try:
                # Buscar el botón de lupa del Workcenter (a la derecha del campo)
                st.info("🔍 Buscando botón de búsqueda de Workcenter...")
                
                # El botón de lupa está cerca del campo "Workcenter"
                workcenter_search_btn = driver.find_element(By.XPATH, 
                    "//label[contains(text(), 'Workcenter')]/..//button | " +
                    "//input[contains(@placeholder, 'Workcenter')]/..//button | " +
                    "//td[contains(text(), 'Workcenter')]/following-sibling::td//button"
                )
                workcenter_search_btn.click()
                st.success("✅ Click en botón de búsqueda de Workcenter")
                
                # Esperar a que aparezca el modal "WORKCENTER PICK LIST"
                st.info("⏳ Esperando modal de Workcenter...")
                time.sleep(1.5)  # Reducido de 2 a 1.5
                
                # Screenshot del modal
                modal_path = os.path.join(download_dir, 'workcenter_modal.png')
                driver.save_screenshot(modal_path)
                st.info("📸 Screenshot del modal: workcenter_modal.png")
                
                # Lista de workcenters a seleccionar (desde JSON)
                workcenters_to_select = CREDENTIALS.get("workcenters", [
                    "HM Empaque",
                    "HM Ensamble de Servicio", 
                    "HM Ensamble Final",
                    "HM Ensamble Frontal 2"
                ])
                
                st.info(f"📋 Seleccionando {len(workcenters_to_select)} workcenters...")
                
                # Seleccionar cada workcenter
                for wc_name in workcenters_to_select:
                    try:
                        # Buscar el checkbox del workcenter específico
                        # El checkbox está en la misma fila que el nombre
                        checkbox = driver.find_element(By.XPATH,
                            f"//td[contains(text(), '{wc_name}')]/..//input[@type='checkbox']"
                        )
                        
                        # Hacer click solo si NO está ya seleccionado
                        if not checkbox.is_selected():
                            checkbox.click()
                            st.info(f"  ✅ Seleccionado: {wc_name}")
                        else:
                            st.info(f"  ✓ Ya estaba seleccionado: {wc_name}")
                        
                        time.sleep(0.2)  # Reducido de 0.3 a 0.2
                        
                    except Exception as e:
                        st.warning(f"  ⚠️ No se pudo seleccionar '{wc_name}': {str(e)[:50]}")
                
                # Hacer click en el botón OK del modal
                st.info("✅ Haciendo click en OK del modal...")
                ok_modal_btn = driver.find_element(By.XPATH,
                    "//button[text()='Ok' or text()='OK'] | " +
                    "//button[contains(@class, 'btn') and contains(text(), 'Ok')]"
                )
                ok_modal_btn.click()
                st.success("✅ Workcenters configurados y modal cerrado")
                time.sleep(1)  # Reducido de 2 a 1
                
            except Exception as e:
                st.error(f"❌ Error configurando Workcenter: {str(e)}")
                # Screenshot de error
                error_wc_path = os.path.join(download_dir, 'workcenter_error.png')
                driver.save_screenshot(error_wc_path)
                st.info(f"📸 Screenshot de error: workcenter_error.png")
        
        # ==========================================
        # PASO 7: Ejecutar - Buscar botón "Search" azul
        # ==========================================
        st.info("▶️ Buscando botón 'Search' para ejecutar reporte...")
        
        try:
            # Método 1: Botón "Search" (visible en screenshot, azul, esquina derecha)
            search_button = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[text()='Search']")))
            search_button.click()
            st.success("✅ Click en botón 'Search'")
        except Exception as e1:
            st.warning(f"Botón 'Search' no encontrado: {e1}")
            
            try:
                # Método 2: Botón submit genérico
                search_button = driver.find_element(By.XPATH, "//button[@type='submit']")
                search_button.click()
                st.success("✅ Click en botón submit")
            except Exception as e2:
                st.warning(f"Botón submit no encontrado: {e2}")
                
                try:
                    # Método 3: Cualquier botón con "Search" o "View"
                    search_button = driver.find_element(By.XPATH, 
                        "//button[contains(text(), 'Search')] | " +
                        "//button[contains(text(), 'View')] | " +
                        "//input[@type='submit']"
                    )
                    search_button.click()
                    st.success("✅ Click en botón encontrado")
                except Exception as e3:
                    st.error(f"No se encontró botón de búsqueda: {e3}")
                    # Último recurso: presionar Enter en el campo de fecha
                    st.info("Presionando Enter como último recurso...")
                    date_input.send_keys(Keys.ENTER)
        
        st.info("⏳ Esperando que el reporte se genere...")
        time.sleep(12)  # Reducido de 20 a 12 (esto es lo más importante)
        
        # Screenshot de debug - ver si el calendario está cerrado
        debug_path = os.path.join(download_dir, 'before_export_debug.png')
        driver.save_screenshot(debug_path)
        st.info(f"📸 Screenshot de debug guardado: before_export_debug.png")
        
        # ==========================================
        # PASO 8: Exportar - ACTUALIZADO PARA DROPDOWN "Export As"
        # ==========================================
        st.info("💾 Buscando botón de exportar...")
        
        export_success = False
        
        # Método 1: Dropdown "Export As"
        try:
            st.info("Método 1: Buscando dropdown 'Export As'...")
            export_as_button = driver.find_element(By.XPATH, 
                "//button[contains(text(), 'Export As')] | " +
                "//a[contains(text(), 'Export As')] | " +
                "//span[contains(text(), 'Export As')] | " +
                "//div[contains(text(), 'Export As')]"
            )
            export_as_button.click()
            st.success("✅ Click en 'Export As'")
            
            # IMPORTANTE: NO esperar mucho, el dropdown se cierra automáticamente
            # Hacer click en CSV inmediatamente
            st.info("🔍 Buscando opción 'CSV' RÁPIDAMENTE...")
            time.sleep(0.5)  # Solo medio segundo
            
            # Buscar "Export to CSV" con WebDriverWait corto
            csv_option = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.XPATH,
                    "//a[contains(text(), 'Export to CSV')] | " +
                    "//a[text()='Export to CSV']"
                ))
            )
            csv_option.click()
            st.success("✅ Click en 'Export to CSV'")
            export_success = True
            
        except Exception as e1:
            st.warning(f"Método 1 falló: {str(e1)[:100]}")
            
            # Método 2: Link directo "Export"
            try:
                st.info("Método 2: Buscando link 'Export'...")
                export_button = driver.find_element(By.XPATH, 
                    "//a[contains(text(), 'Export')] | " +
                    "//button[contains(text(), 'Export')]"
                )
                export_button.click()
                st.success("✅ Click en 'Export'")
                export_success = True
                
            except Exception as e2:
                st.warning(f"Método 2 falló: {str(e2)[:100]}")
                
                # Método 3: Icono de export
                try:
                    st.info("Método 3: Buscando icono de export...")
                    export_icon = driver.find_element(By.XPATH, 
                        "//img[contains(@src, 'excel')] | " +
                        "//img[contains(@src, 'export')] | " +
                        "//i[contains(@class, 'export')]"
                    )
                    export_icon.click()
                    st.success("✅ Click en ícono de export")
                    export_success = True
                    
                except Exception as e3:
                    st.warning(f"Método 3 falló: {str(e3)[:100]}")
                    
                    # Método 4: Buscar CUALQUIER elemento con "export" (case insensitive)
                    try:
                        st.info("Método 4: Búsqueda amplia de 'export'...")
                        export_any = driver.find_element(By.XPATH, 
                            "//*[contains(translate(text(), 'EXPORT', 'export'), 'export')]"
                        )
                        export_any.click()
                        st.success("✅ Click en elemento con 'export'")
                        export_success = True
                    except Exception as e4:
                        st.error(f"Método 4 falló: {str(e4)[:100]}")
        
        if not export_success:
            st.error("❌ No se encontró botón de exportar con ningún método")
            screenshot_path = os.path.join(download_dir, 'no_export_found.png')
            driver.save_screenshot(screenshot_path)
            st.error(f"📸 Screenshot guardado: no_export_found.png")
            st.info("💡 Revisa el screenshot para ver qué hay en la pantalla")
            raise Exception("No se pudo encontrar botón de exportar")

        time.sleep(2)
        
        # Seleccionar CSV si pide formato
        try:
            driver.find_element(By.XPATH, "//a[contains(text(), 'CSV')] | //option[contains(text(), 'CSV')]").click()
            time.sleep(1)
            driver.find_element(By.XPATH, "//button[contains(text(), 'OK') or contains(text(), 'Download')]").click()
        except:
            pass

        st.info("⏬ Descargando archivo...")
        
        # Esperar a que el archivo se descargue (verificación activa)
        max_wait = 30  # 30 segundos máximo
        wait_interval = 2  # Revisar cada 2 segundos
        
        for i in range(0, max_wait, wait_interval):
            time.sleep(wait_interval)
            
            # Revisar si ya hay archivos
            files = []
            for f in os.listdir(download_dir):
                if f.endswith('.csv') or f.endswith('.xlsx') or f.endswith('.xls'):
                    files.append(f)
            
            if files:
                st.success(f"✅ Archivo detectado después de {i+wait_interval} segundos")
                break
            else:
                st.info(f"⏳ Esperando descarga... ({i+wait_interval}/{max_wait}s)")
        
        time.sleep(2)  # Espera final para asegurar que termine
        
        # ==========================================
        # PASO 9: Leer archivo
        # ==========================================
        files = []
        for f in os.listdir(download_dir):
            if f.endswith('.csv') or f.endswith('.xlsx') or f.endswith('.xls'):
                files.append(f)
        
        if files:
            latest_file = max([os.path.join(download_dir, f) for f in files], key=os.path.getctime)
            st.success(f"✅ Archivo: {os.path.basename(latest_file)}")
            
            if latest_file.endswith('.csv'):
                df = pd.read_csv(latest_file)
            else:
                df = pd.read_excel(latest_file)
            return df
        else:
            st.error("❌ No se descargó archivo")
            return None
            
    except Exception as e:
        st.error(f"❌ Error: {str(e)}")
        if driver:
            driver.save_screenshot(os.path.join(download_dir, 'error_final.png'))
        return None
    finally:
        if driver:
            st.info("🔒 Cerrando...")
            driver.quit()

# ==========================================
# INTERFAZ STREAMLIT
# ==========================================

st.markdown("---")

with st.form("config_form"):
    st.subheader("🔐 Credenciales Plex")
    
    # Mostrar usuario pero ocultar contraseña
    if CREDENTIALS.get("username"):
        st.success(f"✅ Usuario configurado: {CREDENTIALS['username']}")
        st.success(f"✅ Contraseña: {'*' * 10} (configurada en plex_credentials.json)")
    else:
        st.error("❌ No hay credenciales en plex_credentials.json")
        st.info("💡 Edita el archivo plex_credentials.json con tus credenciales")
    
    st.markdown("---")
    col3, col4 = st.columns(2)
    with col3:
        start_date = st.date_input("Fecha Inicio", value=date(2025, 12, 18))
    with col4:
        end_date = st.date_input("Fecha Fin", value=date(2025, 12, 18))
    
    st.markdown("---")
    st.subheader("🏭 Workcenters a Incluir")
    st.caption("Selecciona si quieres filtrar por workcenters específicos")
    
    use_workcenter = st.checkbox("Filtrar por Workcenters", value=True)
    
    if use_workcenter:
        st.info(f"""
        Se seleccionarán automáticamente estos workcenters:
        {chr(10).join(['- ' + wc for wc in CREDENTIALS.get('workcenters', [])])}
        """)
    
    st.markdown("---")
    
    submitted = st.form_submit_button("🚀 Descargar OEE Report", type="primary", use_container_width=True)

if submitted:
    # Verificar que hay credenciales
    if not CREDENTIALS.get("username") or not CREDENTIALS.get("password"):
        st.error("❌ Credenciales no configuradas. Edita plex_credentials.json")
        st.stop()
    
    # Corrección de fecha para evitar errores de tupla/None
    def safe_date(d):
        if isinstance(d, tuple): return d[0] if d else date.today()
        if d is None: return date.today()
        return d
        
    s_obj = safe_date(start_date)
    e_obj = safe_date(end_date)
    
    # Formateo compatible Windows/Linux
    import platform
    fmt = '%#m/%#d/%Y' if platform.system() == 'Windows' else '%-m/%-d/%Y'
    
    start_str = s_obj.strftime(fmt)
    end_str = e_obj.strftime(fmt)
    
    # Usar credenciales del JSON
    df = download_oee_report(
        CREDENTIALS["username"], 
        CREDENTIALS["password"], 
        CREDENTIALS.get("company_code", "306713"), 
        start_str, 
        end_str, 
        workcenter="FILTER" if use_workcenter else None
    )
    
    if df is not None:
        st.success("✅ Datos descargados exitosamente")
        
        # ==========================================
        # PROCESAR MÉTRICAS OEE
        # ==========================================
        st.markdown("---")
        st.subheader("📊 Análisis OEE por Workcenter")
        
        try:
            # Calcular métricas agrupadas por workcenter
            with st.spinner("Calculando métricas OEE..."):
                oee_summary = create_oee_summary_report(df)
            
            # Mostrar totales de planta
            st.markdown("### 🏭 Totales de Planta")
            col1, col2, col3, col4, col5 = st.columns(5)
            
            plant = oee_summary['plant_total']
            col1.metric("OEE Planta", f"{plant['Plant_OEE_%']:.1f}%")
            col2.metric("Disponibilidad", f"{plant['Plant_Availability_%']:.1f}%")
            col3.metric("Performance", f"{plant.get('Plant_Performance_%', 0):.1f}%")
            col4.metric("Calidad", f"{plant['Plant_Quality_%']:.1f}%")
            col5.metric("Cantidad Buena", f"{plant['Total_Good_Qty']:,.0f}")
            
            # Métricas por Workcenter
            st.markdown("### 📋 Métricas por Workcenter")
            
            wc_metrics = oee_summary['summary_by_workcenter']
            
            # Formatear DataFrame para display
            display_cols = [
                'Workcenter',
                'Good_Qty', 'Rejected_Qty', 'Scrap_Qty', 'Total_Count',
                'Operating_Hrs_Total', 'Plan_Hrs_Total', 'Downtime_Total',
                'Quality_%', 'Availability_%', 'Performance_%', 'OEE_%'
            ]
            
            display_df = wc_metrics[[col for col in display_cols if col in wc_metrics.columns]]
            
            # Aplicar estilo condicional
            def highlight_oee(val):
                """Colorear OEE según valores"""
                try:
                    val_num = float(val)
                    if val_num >= 85:
                        return 'background-color: #86efac; color: black'  # Verde
                    elif val_num >= 70:
                        return 'background-color: #fef08a; color: black'  # Amarillo
                    else:
                        return 'background-color: #fca5a5; color: black'  # Rojo
                except:
                    return ''
            
            def highlight_total_row(row):
                """Destacar fila de TOTAL GENERAL"""
                if row['Workcenter'] == 'TOTAL GENERAL':
                    return ['background-color: #3b82f6; color: white; font-weight: bold'] * len(row)
                return [''] * len(row)
            
            styled_df = display_df.style.apply(
                highlight_total_row, axis=1
            ).applymap(
                highlight_oee, 
                subset=['OEE_%'] if 'OEE_%' in display_df.columns else []
            ).format({
                col: '{:,.0f}' for col in display_df.columns 
                if col in ['Good_Qty', 'Rejected_Qty', 'Scrap_Qty', 'Total_Count']
            }).format({
                col: '{:.2f}' for col in display_df.columns 
                if col.endswith('_%')
            }).format({
                col: '{:.1f}' for col in display_df.columns 
                if col in ['Operating_Hrs_Total', 'Plan_Hrs_Total', 'Downtime_Total']
            })
            
            st.dataframe(styled_df, use_container_width=True)
            
            # Top Performers
            if oee_summary['top_performers']:
                st.markdown("### 🏆 Top Performers (OEE ≥ 85%)")
                top_df = pd.DataFrame(oee_summary['top_performers'])
                st.dataframe(
                    top_df[['Workcenter', 'OEE_%', 'Quality_%', 'Availability_%', 'Performance_%']], 
                    use_container_width=True
                )
            
            # Áreas de atención
            if oee_summary['areas_of_concern']:
                st.markdown("### ⚠️ Áreas de Atención (OEE < 70% o Quality < 95%)")
                concern_df = pd.DataFrame(oee_summary['areas_of_concern'])
                st.dataframe(
                    concern_df[['Workcenter', 'OEE_%', 'Quality_%', 'Availability_%', 'Performance_%']], 
                    use_container_width=True
                )
            
            # Comparación con valores originales si existen
            if 'SSI Performance' in wc_metrics.columns:
                st.markdown("### 🔍 Validación de Cálculos")
                st.caption("Comparación entre valores calculados y reportados por Plex")
                
                validation_cols = [
                    'Workcenter',
                    'Performance_%', 'SSI Performance', 'Performance_Diff',
                    'Availability_%', 'Availability', 'Availability_Diff',
                    'Quality_%', 'Quality', 'Quality_Diff'
                ]
                
                validation_df = wc_metrics[[col for col in validation_cols if col in wc_metrics.columns]]
                st.dataframe(validation_df, use_container_width=True)
            
        except Exception as e:
            st.error(f"❌ Error calculando métricas OEE: {e}")
            st.exception(e)
        
        # Datos originales
        st.markdown("---")
        st.subheader("📄 Datos Originales de Plex")
        st.dataframe(df, use_container_width=True)