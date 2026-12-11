import os
import re
import time
import yaml
from datetime import datetime
from openpyxl import Workbook
from playwright.sync_api import sync_playwright

def load_config(path="config.yaml"):
    with open(path, "r", encoding="utf-8") as file:
        return yaml.safe_load(file)

def clean_price(price_text):
    if not price_text:
        return 0
    digits = re.sub(r"[^\d]", "", price_text)
    return int(digits) if digits else 0

def scrape_klikindomaret(base_url, start_page, max_pages, delay):
    results = []
    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,
            args=["--disable-blink-features=AutomationControlled", "--no-sandbox"]
        )
        context = browser.new_context(
            viewport={"width": 1366, "height": 768},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
        )
        page_obj = context.new_page()

        for page_num in range(start_page, max_pages + 1):
            url = base_url.format(page=page_num)
            print(f"[PAGE {page_num}] Membuka: {url}")

            try:
                page_obj.goto(url, wait_until="domcontentloaded", timeout=45000)
                page_obj.wait_for_timeout(4000)

                for scroll_pos in range(300, 3000, 600):
                    page_obj.evaluate(f"window.scrollTo(0, {scroll_pos})")
                    page_obj.wait_for_timeout(400)
            except Exception as e:
                print(f"[ERROR] Gagal memuat halaman {page_num}: {e}")
                break

            extracted_items = page_obj.evaluate("""() => {
                const items = [];
                const productLinks = document.querySelectorAll('a[href*="/product/"]');
                const seenUrls = new Set();

                productLinks.forEach(link => {
                    const href = link.href;
                    if (seenUrls.has(href)) return;

                    let card = link.parentElement;
                    for (let i = 0; i < 5; i++) {
                        if (card && card.innerText && card.innerText.includes('Rp')) {
                            break;
                        }
                        if (card) card = card.parentElement;
                    }

                    if (card && card.innerText.includes('Rp')) {
                        seenUrls.add(href);
                        const lines = card.innerText.split('\n').map(l => l.trim()).filter(Boolean);
                        
                        const priceLines = lines.filter(l => /^Rp\s*[\d.]+/i.test(l));
                        const activePrice = priceLines.length > 0 ? priceLines[priceLines.length - 1] : '';

                        const titleLine = lines.find(l => 
                            !l.includes('Rp') && 
                            !l.includes('%') && 
                            l.toLowerCase() !== 'beli' && 
                            l.toLowerCase() !== '+ keranjang' &&
                            l.length > 5
                        );

                        if (titleLine && activePrice) {
                            items.push({
                                title: titleLine,
                                raw_price: activePrice,
                                url: href
                            });
                        }
                    }
                });
                return items;
            }""")

            if not extracted_items:
                print(f"[INFO] Tidak ada produk ditemukan di halaman {page_num}.")
                break

            print(f"   -> Berhasil mengambil {len(extracted_items)} produk.")
            for item in extracted_items:
                results.append({
                    "Halaman": page_num,
                    "Nama Barang": item["title"],
                    "Harga Teks": item["raw_price"],
                    "Harga Angka": clean_price(item["raw_price"]),
                    "Link Produk": item["url"]
                })

            time.sleep(delay)

        browser.close()
    return results

def save_to_excel(data, base_name):
    os.makedirs("output", exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filepath = f"output/{base_name}_{timestamp}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Produk KlikIndomaret"

    headers = ["Halaman", "Nama Barang", "Harga Teks", "Harga Angka", "Link Produk"]
    ws.append(headers)

    for row in data:
        ws.append([row[h] for h in headers])

    wb.save(filepath)
    print(f"[SUKSES] {len(data)} data disimpan ke {filepath}")

def main():
    config = load_config()
    base_url = os.getenv("TARGET_URL") or config["target"]["base_url"]
    max_pages = int(os.getenv("MAX_PAGES") or config["target"]["max_pages"])
    start_page = config["target"]["start_page"]
    delay = config["target"]["delay_seconds"]
    base_name = config["output"]["filename"]

    data = scrape_klikindomaret(base_url, start_page, max_pages, delay)
    if data:
        save_to_excel(data, base_name)
    else:
        print("[WARNING] Tidak ada data yang berhasil diambil.")

if __name__ == "__main__":
    main()
