"""
SCRAPER - Avellaneda a un Toque
Instalacion (una sola vez en la terminal):
    pip install playwright openpyxl
    playwright install chromium

Correr:
    python scraper_avellaneda.py
"""

import asyncio, re, json, openpyxl, os
from playwright.async_api import async_playwright

BASE = "https://www.avellanedaauntoque.com"
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
LINKS_FILE = "links.json"
OUTPUT = "locales_avellaneda.xlsx"

# ─── PASO 1: recolectar links ─────────────────────────────────────────────────

async def recolectar_links(page):
    print("🔍 Buscando todos los locales...")
    await page.goto(BASE + "/r", timeout=60000)
    await asyncio.sleep(5)

    links = set()
    sin_cambios = 0
    while sin_cambios < 8:
        prev = len(links)
        for a in await page.query_selector_all("a[href]"):
            href = await a.get_attribute("href") or ""
            if "/p/" in href:
                url = (BASE + href if href.startswith("/") else href).split("?")[0]
                links.add(url)
        await page.evaluate("window.scrollBy(0, 2000)")
        await asyncio.sleep(2)
        sin_cambios = 0 if len(links) > prev else sin_cambios + 1
        if len(links) > prev:
            print(f"   → {len(links)} locales encontrados...")

    print(f"✅ Total: {len(links)} locales")
    with open(LINKS_FILE, "w") as f:
        json.dump(list(links), f)
    return list(links)

# ─── PASO 2: extraer datos de cada local ─────────────────────────────────────

async def extraer_datos(page, url):
    nombre, direccion, telefono = "", "", ""
    try:
        await page.goto(url, timeout=20000)
        await asyncio.sleep(2)

        # Extraer datos del JSON interno de Next.js
        raw = await page.evaluate("() => JSON.stringify(window.__NEXT_DATA__ || {})")
        txt = json.dumps(json.loads(raw))

        # Telefono / WhatsApp
        for pat in [r'549(\d{10})', r'54\s?9\s?(\d{2})\s?(\d{4})\s?(\d{4})']:
            m = re.search(pat, txt)
            if m:
                telefono = "+549" + "".join(m.groups())
                break

        # Nombre del local
        for key in ["storeName", "localName", "businessName", "shopName", "name"]:
            m = re.search(f'"{key}":"([^"]+)"', txt)
            if m and len(m.group(1)) > 1:
                nombre = m.group(1)
                break

        # Nombre desde pantalla si no lo encontro en JSON
        if not nombre:
            el = await page.query_selector("h1")
            if el:
                nombre = (await el.inner_text()).strip()

        # Direccion
        for key in ["address", "street", "direccion", "location", "streetAddress"]:
            m = re.search(f'"{key}":"([^"]+)"', txt)
            if m and len(m.group(1)) > 2:
                direccion = m.group(1)
                break

        # Si todavia no tiene telefono, intentar clickear boton y capturar popup
        if not telefono:
            try:
                btn = await page.query_selector("button[class*='whatsapp'], a[href*='wa.me']")
                if btn:
                    tag = await btn.evaluate("el => el.tagName")
                    if tag == "A":
                        href = await btn.get_attribute("href") or ""
                        m = re.search(r"wa\.me/(\d+)", href)
                        if m:
                            telefono = "+" + m.group(1)
                    else:
                        async with page.expect_popup(timeout=5000) as popup_info:
                            await btn.click()
                        popup = await popup_info.value
                        m = re.search(r"wa\.me/(\d+)", popup.url)
                        if m:
                            telefono = "+" + m.group(1)
                        await popup.close()
            except:
                pass

    except:
        pass

    return nombre, direccion, telefono

# ─── MAIN ─────────────────────────────────────────────────────────────────────

async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page = await browser.new_page(user_agent=UA)

        # Cargar links (si ya los tenia, los reutiliza)
        if os.path.exists(LINKS_FILE):
            links = json.load(open(LINKS_FILE))
            print(f"📂 {len(links)} links ya guardados, saltando recoleccion")
        else:
            links = await recolectar_links(page)

        # Preparar Excel
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Locales"
        ws.append(["Local", "Direccion", "WhatsApp", "URL"])

        print(f"\n📋 Extrayendo datos de {len(links)} locales...\n")
        con_tel = 0

        for i, url in enumerate(links, 1):
            nombre, direccion, telefono = await extraer_datos(page, url)
            ws.append([nombre, direccion, telefono, url])
            if telefono:
                con_tel += 1

            # Guardar cada 50
            if i % 50 == 0:
                wb.save(OUTPUT)
                print(f"   [{i}/{len(links)}] guardado — con tel: {con_tel}")

            await asyncio.sleep(1)

        wb.save(OUTPUT)
        await browser.close()

        print(f"\n✅ Listo!")
        print(f"   Total locales : {len(links)}")
        print(f"   Con WhatsApp  : {con_tel}")
        print(f"   Archivo       : {OUTPUT}")

asyncio.run(main())
