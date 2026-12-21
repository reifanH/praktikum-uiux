from pathlib import Path
from playwright.sync_api import sync_playwright

root = Path(__file__).resolve().parent
shots = root / "screenshots"
shots.mkdir(exist_ok=True)

with sync_playwright() as p:
    browser = p.chromium.launch()
    page = browser.new_page(viewport={"width": 1280, "height": 720}, device_scale_factor=1)

    page.goto("http://127.0.0.1:4173/index.html")
    page.screenshot(path=str(shots / "index.png"), full_page=True)

    page.goto("http://127.0.0.1:4173/percobaan1.html")
    page.screenshot(path=str(shots / "percobaan1.png"), full_page=True)

    page.goto("http://127.0.0.1:4173/percobaan2.html")
    page.fill("#panjang", "8")
    page.fill("#lebar", "5")
    page.click("#hitung")
    page.screenshot(path=str(shots / "percobaan2.png"), full_page=True)

    page.goto("http://127.0.0.1:4173/percobaan3.html")
    page.click("#ubah")
    page.screenshot(path=str(shots / "percobaan3.png"), full_page=True)

    page.goto("http://127.0.0.1:4173/percobaan4.html")
    page.fill("#nama", "Muhammad Reifan")
    page.screenshot(path=str(shots / "percobaan4.png"), full_page=True)

    page.goto("http://127.0.0.1:4173/percobaan5.html")
    page.fill("#nama", "Muhammad Reifan")
    page.click("#tambah")
    page.fill("#nama", "Andi")
    page.click("#tambah")
    page.screenshot(path=str(shots / "percobaan5.png"), full_page=True)

    page.goto("http://127.0.0.1:4173/mandiri.html")
    for nama, nilai in [("Andi", "90"), ("Anton", "50"), ("Budi", "80")]:
        page.fill("#nama", nama)
        page.fill("#nilai", nilai)
        page.click("#proses")
    page.screenshot(path=str(shots / "mandiri.png"), full_page=True)
    browser.close()
