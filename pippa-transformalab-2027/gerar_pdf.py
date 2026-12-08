"""
Gera PDF do index.html com Playwright (Chromium headless).
Usa @page CSS do próprio HTML + preferCSSPageSize para margens corretas.
"""
import asyncio
from pathlib import Path
from playwright.async_api import async_playwright

HTML_PATH = Path(__file__).parent / "index.html"
OUTPUT_DIR = Path(r"C:\Users\julio.albuquerque\Desktop\UPP\2026\Entregas Individuais - 2026\Entrega 03")
OUTPUT_PATH = OUTPUT_DIR / "Entrega 03. TransformaLab — Plano Nacional de Implementação 2027.pdf"


async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch()
        page = await browser.new_page()

        await page.emulate_media(color_scheme="light")

        file_url = HTML_PATH.resolve().as_uri()
        await page.goto(file_url, wait_until="networkidle")

        await page.wait_for_timeout(2000)

        await page.pdf(
            path=str(OUTPUT_PATH),
            format="A4",
            print_background=True,
            prefer_css_page_size=True,
            margin={"top": "0", "right": "0", "bottom": "0", "left": "0"},
        )

        await browser.close()
        print(f"PDF gerado: {OUTPUT_PATH}")


if __name__ == "__main__":
    asyncio.run(main())
