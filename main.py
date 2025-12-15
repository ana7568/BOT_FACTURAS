import os
import time
import re
import io
import requests
import pdfplumber
import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import TimeoutException


# ===========================
# CONFIGURACIÓN GENERAL
# ===========================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

URL_PORTAL = "https://portalcomercial.claro.com.co/Front_PortalComercial/controlseguridad/login-dos.asp"

RUTA_DRIVER = os.path.join(BASE_DIR, "chromedriver.exe")

RUTA_EXCEL_ENTRADA = os.path.join(BASE_DIR, "facturas_lista.xlsx")
RUTA_EXCEL_SALIDA = os.path.join(BASE_DIR, "DETALLE_FACTURAS.xlsx")

# Umbral de IVA para equipos (no HALF SIM)
# Equipos con VR. UNITARIO > 1.095.578 tienen IVA del 19%
UMBRAL_IVA_EQUIPOS = 1095578


# ===========================
# INICIAR NAVEGADOR
# ===========================
def iniciar_navegador():
    options = webdriver.ChromeOptions()
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)
    options.add_argument("--disable-blink-features=AutomationControlled")

    service = Service(RUTA_DRIVER)
    driver = webdriver.Chrome(service=service, options=options)
    driver.maximize_window()
    return driver


# ===========================
# CAMBIO A FRAME "content"
# ===========================
def ir_a_frame_content(driver, wait):
    driver.switch_to.default_content()

    try:
        wait.until(EC.frame_to_be_available_and_switch_to_it((By.NAME, "content")))
        return
    except Exception:
        pass

    try:
        wait.until(EC.frame_to_be_available_and_switch_to_it((By.NAME, "PPAL")))
        wait.until(EC.frame_to_be_available_and_switch_to_it((By.NAME, "content")))
    except Exception as e:
        print("❌ No pude entrar al frame 'content'. Revisa si el nombre cambió.")
        raise e


# ===========================
# BUSCAR FACTURA EN EL PORTAL
# ===========================
def buscar_factura(driver, numero_factura):
    wait = WebDriverWait(driver, 15)

    ir_a_frame_content(driver, wait)

    campo_factura = wait.until(
        EC.presence_of_element_located((
            By.XPATH,
            "//input[@type='text' and "
            "(contains(@name,'Numped') or contains(@id,'Numped') or "
            " contains(@name,'Fact') or contains(@id,'Fact'))]"
        ))
    )
    campo_factura.clear()
    campo_factura.send_keys(str(numero_factura))

    btn_buscar = driver.find_element(
        By.XPATH,
        "//input[( @type='button' or @type='submit') and contains(@value,'Buscar')]"
    )
    btn_buscar.click()

    print(f"🔍 Buscando factura {numero_factura}...")
    time.sleep(2)


# ===========================
# LEER PDF EN MEMORIA (SIN GUARDAR)
# ===========================
def descargar_pdf_factura(driver, numero_factura):
    """
    Lee el PDF directamente desde el visor del portal SIN GUARDARLO EN DISCO.
    Devuelve los bytes del PDF.
    """
    wait = WebDriverWait(driver, 20)

    ir_a_frame_content(driver, wait)

    elemento_pdf = wait.until(
        EC.presence_of_element_located((
            By.CSS_SELECTOR,
            "embed[type='application/pdf'], iframe[src*='.pdf']"
        ))
    )

    pdf_url = elemento_pdf.get_attribute("src")
    print(f"📄 URL del PDF de la factura {numero_factura}: {pdf_url}")

    cookies_selenium = driver.get_cookies()
    cookies = {c["name"]: c["value"] for c in cookies_selenium}

    resp = requests.get(pdf_url, cookies=cookies, timeout=120)
    resp.raise_for_status()

    print("💾 PDF cargado en memoria.")
    return resp.content   # bytes


# ===========================
# EXTRAER INFO DEL PDF
# ===========================
def procesar_pdf_factura(pdf_bytes, numero_factura):
    """
    Devuelve filas con:
    FECHA, FACTURA, IMEI, REFERENCIA, VALOR, IVA, DESCUENTO, TOTAL

    Reglas:
    - Si la factura es SOLO HALF SIM:
         * Si #SIM > 50  → una sola fila resumen con el TOTAL.
         * Si #SIM <= 50 → todas las SIM con su serial (detalle).
    - Si la factura tiene EQUIPOS + SIM:
         * Siempre traer TODO el detalle (equipos + SIM).
    - IVA:
         * HALF SIM → 19%
         * Equipos con VALOR > UMBRAL_IVA_EQUIPOS → 19%
         * Todo lo demás → 0
       El IVA se calcula sobre (VALOR – DESCUENTO).
    """

    resultados = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        texto_completo = ""
        for page in pdf.pages:
            texto_completo += (page.extract_text() or "") + "\n"

    lineas = [l.strip() for l in texto_completo.splitlines() if l.strip()]

    # ===== FECHA DOCUMENTO (solo fecha) =====
    fecha_doc = ""
    for i, linea in enumerate(lineas):
        if "FECHA DOCUMENTO" in linea.upper():
            if i + 1 < len(lineas):
                fecha_line = lineas[i + 1].strip()
                token = fecha_line.split()[-1]  # Ej: "Noviembre/10/2025"
                m = re.match(r"([A-Za-zÁÉÍÓÚñÑ]+)\/(\d{2})\/(\d{4})", token)
                if m:
                    nombre_mes, dia, anio = m.groups()
                    meses = {
                        "ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4,
                        "MAYO": 5, "JUNIO": 6, "JULIO": 7, "AGOSTO": 8,
                        "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10,
                        "NOVIEMBRE": 11, "DICIEMBRE": 12,
                    }
                    mesnum = meses.get(nombre_mes.upper(), 0)
                    if mesnum:
                        fecha_doc = f"{int(dia)}/{mesnum:02d}/{anio}"
                    else:
                        fecha_doc = token
                else:
                    fecha_doc = fecha_line
            break

    # Patrones
    patron_item = re.compile(
        r"^(\d{5,})\s+(.+?)\s+(\d+)\s+PZA\s+([\d\.\,]+)\s+([\d\.\,]+)"
    )
    patron_imei = re.compile(r"\b\d{15,20}\b")
    patron_descuento = re.compile(r"Dcto\s+Comercial\s+([\d\.\,]+)-")

    # ===== PASO 1: detectar si es factura SOLO HALF SIM (por ítems) =====
    items = []
    for linea in lineas:
        m_it = patron_item.match(linea)
        if m_it:
            _codigo, desc, _cant, _vunit, vtotal = m_it.groups()
            items.append((desc.strip(), vtotal.strip()))

    solo_half_sim = False
    if items and all(desc.upper().startswith("HALF SIM") for desc, _ in items):
        solo_half_sim = True

    # ===== PASO 2: construir detalle normal y contar SIM =====
    item_actual = None            # último item
    indices_item_actual = []      # índices en resultados de ese item
    sim_count = 0                 # cuántas SIM HALF se crean

    for linea in lineas:
        # 1) ¿Es una línea de item?
        m_item = patron_item.match(linea)
        if m_item:
            codigo, desc, cant, vunit, vtotal = m_item.groups()
            item_actual = {
                "codigo": codigo,
                "descripcion": desc.strip(),
                "cantidad": int(cant),
                "vr_unit": vunit.strip(),
                "vr_total_item": vtotal.strip(),
            }
            indices_item_actual = []
            continue

        # 2) Si hay item_actual, ¿esta línea trae IMEIs / seriales?
        if item_actual:
            imeis = patron_imei.findall(linea)
            if imeis:
                desc = item_actual["descripcion"]
                vunit = item_actual["vr_unit"]

                try:
                    valor_num = float(vunit.replace(".", "").replace(",", "."))
                except Exception:
                    valor_num = 0.0

                desc_upper = desc.upper()

                # ¿Este item debe llevar IVA?
                es_half = desc_upper.startswith("HALF SIM")
                es_equipo_con_iva = (not es_half) and (valor_num > UMBRAL_IVA_EQUIPOS)

                # IVA inicial, se recalcula si luego hay descuento
                if es_half or es_equipo_con_iva:
                    iva_num = round(valor_num * 0.19)
                else:
                    iva_num = 0

                iva_str = f"{iva_num:,.0f}".replace(",", ".") if iva_num else "0"

                for imei in imeis:
                    total_sin_desc = valor_num + iva_num
                    rec = {
                        "FECHA": fecha_doc,
                        "FACTURA": str(numero_factura),
                        "IMEI": imei,
                        "REFERENCIA": desc,
                        "VALOR": vunit,
                        "IVA": iva_str,
                        "DESCUENTO": "",
                        "TOTAL": f"{total_sin_desc:,.0f}".replace(",", "."),
                    }
                    resultados.append(rec)
                    indices_item_actual.append(len(resultados) - 1)

                    if es_half:
                        sim_count += 1

                continue

            # 3) ¿Es una línea de DESCUENTO para el item_actual?
            m_desc = patron_descuento.search(linea)
            if m_desc and indices_item_actual:
                desc_total_str = m_desc.group(1)  # ej. "97.000" o "105.000"
                try:
                    desc_total = float(desc_total_str.replace(".", "").replace(",", "."))
                except Exception:
                    desc_total = 0.0

                # Descuento es por referencia, NO se reparte.
                desc_por_imei = round(desc_total)
                desc_por_imei_str = f"{desc_por_imei:,.0f}".replace(",", ".")

                for idx in indices_item_actual:
                    resultados[idx]["DESCUENTO"] = desc_por_imei_str

                    # Valor unitario como número
                    vunit_str = resultados[idx]["VALOR"]
                    try:
                        val_num = float(vunit_str.replace(".", "").replace(",", "."))
                    except Exception:
                        val_num = 0.0

                    ref_upper = resultados[idx]["REFERENCIA"].upper()
                    es_half = ref_upper.startswith("HALF SIM")
                    es_equipo_con_iva = (not es_half) and (val_num > UMBRAL_IVA_EQUIPOS)

                    # Base para IVA: VALOR - DESCUENTO
                    base_iva = max(val_num - desc_por_imei, 0)

                    if es_half or es_equipo_con_iva:
                        iva_num2 = round(base_iva * 0.19)
                    else:
                        iva_num2 = 0

                    iva_str2 = f"{iva_num2:,.0f}".replace(",", ".") if iva_num2 else "0"
                    resultados[idx]["IVA"] = iva_str2

                    total_num = base_iva + iva_num2
                    resultados[idx]["TOTAL"] = f"{total_num:,.0f}".replace(",", ".")

                indices_item_actual = []

    # ===== PASO 3: aplicar reglas de resumen SOLO para facturas SOLO SIM =====
    if solo_half_sim:
        print(f"ℹ Factura {numero_factura} es SOLO HALF SIM. SIM encontradas: {sim_count}")
        if sim_count > 50:
            # Sumamos todos los VR.TOTAL de los items HALF SIM
            total_factura_num = 0.0
            for desc, vtotal in items:
                try:
                    total_factura_num += float(vtotal.replace(".", "").replace(",", "."))
                except Exception:
                    pass

            total_str = f"{total_factura_num:,.0f}".replace(",", ".")
            resultados_resumen = [{
                "FECHA": fecha_doc,
                "FACTURA": str(numero_factura),
                "IMEI": "",
                "REFERENCIA": "TOTAL FACTURA HALF SIM (RESUMEN)",
                "VALOR": "",
                "IVA": "",
                "DESCUENTO": "",
                "TOTAL": total_str,
            }]
            print(f"✅ Factura {numero_factura} SOLO SIM con más de 50 seriales. Resumen TOTAL: {total_str}")
            return resultados_resumen
        else:
            print(f"✅ Factura {numero_factura} SOLO SIM con {sim_count} seriales. Se deja detalle completo.")

    # Si no es solo SIM, o es solo SIM pero <=50 → devolvemos detalle
    print(f"✅ {len(resultados)} registros finales en factura {numero_factura}")
    return resultados


# ===========================
# PROGRAMA PRINCIPAL
# ===========================
def main():
    # 1) Abrir navegador y portal de login
    driver = iniciar_navegador()
    driver.get(URL_PORTAL)

    print("🔵 Portal de Claro abierto.")
    input(
        "\n➡ Inicia sesión en el portal, entra al módulo donde se consulta la factura "
        "por número y se ve el PDF.\n"
        "Cuando estés en esa pantalla, presiona ENTER aquí para que el BOT continúe..."
    )

    # 2) Leer Excel de entrada
    print("📂 Leyendo archivo de facturas:", RUTA_EXCEL_ENTRADA)
    df_in = pd.read_excel(RUTA_EXCEL_ENTRADA)

    # Detectar columna de factura
    col_factura = None
    for posible in ["Numero", "NUMERO", "FACTURA", "Factura"]:
        if posible in df_in.columns:
            col_factura = posible
            break

    if not col_factura:
        print("❌ El archivo debe tener una columna llamada 'FACTURA' o 'Numero'.")
        driver.quit()
        return

    todas_las_filas = []

    # 3) Recorrer cada factura
    for num in df_in[col_factura]:
        if pd.isna(num):
            continue

        numero_factura = str(num).strip()
        if not numero_factura:
            continue

        print("\n===============================")
        print(f"🧾 Procesando factura: {numero_factura}")

        try:
            # 1) Buscar la factura en el portal
            buscar_factura(driver, numero_factura)

            # 2) Revisar si salió el mensaje "La Factura XXXX no existe"
            html = driver.page_source.upper()
            if "LA FACTURA" in html and "NO EXISTE" in html:
                print(f"❗ La factura {numero_factura} NO EXISTE en el portal. Se omite.")
                # Agregar registro marcando que no existe
                todas_las_filas.append({
                    "FECHA": "",
                    "FACTURA": numero_factura,
                    "IMEI": "",
                    "REFERENCIA": "FACTURA NO EXISTE EN PORTAL",
                    "VALOR": "",
                    "IVA": "",
                    "DESCUENTO": "",
                    "TOTAL": "",
                })
                input("   Da clic en OK y vuelve manualmente al módulo de consulta.\n"
                      "   Cuando ya estés otra vez en la pantalla de búsqueda, presiona ENTER aquí para continuar...")
                continue

            # 3) Si existe, descargar PDF en memoria
            pdf_bytes = descargar_pdf_factura(driver, numero_factura)

            # 4) Procesar el PDF
            registros = procesar_pdf_factura(pdf_bytes, numero_factura)
            print(f"👉 registros encontrados para {numero_factura}: {len(registros)}")

            # 5) Acumular filas
            todas_las_filas.extend(registros)

        except TimeoutException:
            html = driver.page_source.upper()
            if "LA FACTURA" in html and "NO EXISTE" in html:
                print(f"❗ La factura {numero_factura} NO EXISTE (timeout). Se omite.")
                todas_las_filas.append({
                    "FECHA": "",
                    "FACTURA": numero_factura,
                    "IMEI": "",
                    "REFERENCIA": "FACTURA NO EXISTE EN PORTAL",
                    "VALOR": "",
                    "IVA": "",
                    "DESCUENTO": "",
                    "TOTAL": "",
                })
            else:
                print(f"⚠ Timeout procesando la factura {numero_factura}. Se omite.")
                todas_las_filas.append({
                    "FECHA": "",
                    "FACTURA": numero_factura,
                    "IMEI": "",
                    "REFERENCIA": "ERROR TIMEOUT AL PROCESAR FACTURA (REVISAR MANUAL)",
                    "VALOR": "",
                    "IVA": "",
                    "DESCUENTO": "",
                    "TOTAL": "",
                })
            input("   Verifica que sigas en el módulo de consulta y presiona ENTER para continuar...")
            continue

        except Exception as e:
            print(f"⚠ Error procesando la factura {numero_factura}: {e}")
            todas_las_filas.append({
                "FECHA": "",
                "FACTURA": numero_factura,
                "IMEI": "",
                "REFERENCIA": "ERROR PROCESANDO FACTURA (REVISAR MANUAL)",
                "VALOR": "",
                "IVA": "",
                "DESCUENTO": "",
                "TOTAL": "",
            })
            input("   Revisa el portal (módulo de consulta) y presiona ENTER para seguir con la siguiente factura...")
            continue

    # 4) Guardar resultados en Excel
    print(f"\n🔢 TOTAL FILAS ACUMULADAS EN ESTA EJECUCIÓN: {len(todas_las_filas)}")

    if todas_las_filas:
        df_out = pd.DataFrame(todas_las_filas)
        print(f"📁 El Excel de salida será: {RUTA_EXCEL_SALIDA}")
        try:
            df_out.to_excel(RUTA_EXCEL_SALIDA, index=False)
            print(f"💾 Detalle guardado correctamente en:\n{RUTA_EXCEL_SALIDA}")
        except PermissionError:
            nuevo_nombre = os.path.join(
                BASE_DIR,
                f"DETALLE_FACTURAS_{int(time.time())}.xlsx"
            )
            df_out.to_excel(nuevo_nombre, index=False)
            print("⚠ No pude sobrescribir DETALLE_FACTURAS.xlsx (posiblemente está abierto).")
            print(f"   Guardé el archivo con otro nombre:\n{nuevo_nombre}")
    else:
        print("\n⚠ No se obtuvo ningún registro nuevo. No se modificó el archivo de salida.")

    input("\nFin del proceso. Presiona ENTER para cerrar el navegador...")
    driver.quit()


if __name__ == "__main__":
    main()
