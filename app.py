import asyncio
import nest_asyncio
from playwright.async_api import async_playwright
import openpyxl

nest_asyncio.apply()

EXCEL_FILE = "links.xlsx"
PARALLEL_PAGES = 1
SAVE_INTERVAL = 1


async def get_value_from_label(page, label):
    try:
        locator = page.locator(
            f"xpath=//div[contains(@class,'x-about-this-item')]"
            f"//dt[normalize-space()='{label}']/following-sibling::dd[1]"
        )
        return (await locator.first.inner_text()).strip()
    except:
        return "N/A"


async def get_title(page):
    try:
        return (await page.locator("h1.x-item-title__mainTitle span").inner_text()).strip()
    except:
        return "N/A"


async def get_price(page):
    try:
        return (await page.locator(".x-price-primary span").inner_text()).strip()
    except:
        return "N/A"


async def get_sold(page):
    try:
        return (await page.locator(".x-quantity__availability span:nth-child(2)").inner_text()).strip()
    except:
        return "N/A"


async def scrape_single(page, url):

    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=60000)

        await page.wait_for_timeout(4000)

        if "something went wrong" in (await page.content()).lower():
            print("Retrying due to eBay error page...")
            await page.reload(wait_until="domcontentloaded")
            await page.wait_for_timeout(3000)

        await page.wait_for_selector("h1", timeout=15000)

        title = await get_title(page)
        price = await get_price(page)
        sold = await get_sold(page)

        brand = await get_value_from_label(page, "Brand")
        type_ = await get_value_from_label(page, "Type")
        mpn = await get_value_from_label(page, "Manufacturer Part Number")
        reference = await get_value_from_label(page, "Reference OE/OEM Number")
        interchange = await get_value_from_label(page, "Interchange Part Number")
        ean = await get_value_from_label(page, "EAN")
        productType = await get_value_from_label(page, "Product Type")
        tradeNumbers = await get_value_from_label(page, "TradeNumber(s)")
        material = await get_value_from_label(page, "Material")
        manufacturer = await get_value_from_label(page, "Manufacturer")
        diameter = await get_value_from_label(page, "Diameter [mm]")
        gasket = await get_value_from_label(page, "Gasket Design")

        return [
            title, price, sold, brand, type_, mpn, reference,
            interchange, ean, productType, tradeNumbers,
            material, manufacturer, diameter, gasket
        ]

    except:
        return ["N/A"] * 15


async def worker(name, context, queue, ws, wb, save_counter):

    page = await context.new_page()

    while True:

        row, url = await queue.get()

        if url is None:
            break

        print(f"Worker {name} → Row {row}")

        data = await scrape_single(page, url)

        for col, value in enumerate(data, start=2):
            ws.cell(row=row, column=col).value = value

        save_counter[0] += 1

        if save_counter[0] % SAVE_INTERVAL == 0:
            wb.save(EXCEL_FILE)
            print("Excel batch saved")

        queue.task_done()

    await page.close()


async def main():

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    queue = asyncio.Queue()

    for row in range(2, ws.max_row + 1):
        url = ws[f"A{row}"].value
        if url:
            queue.put_nowait((row, url))

    async with async_playwright() as p:

        browser = await p.chromium.launch(headless=False)

        context = await browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36",
            viewport={"width": 1280, "height": 720}
        )
        await context.route(
            "**/*.{png,jpg,jpeg,webp,gif,svg}",
            lambda route: route.abort()
        )

        workers = []
        save_counter = [0]

        for i in range(PARALLEL_PAGES):
            workers.append(
                asyncio.create_task(
                    worker(i, context, queue, ws, wb, save_counter)
                )
            )

        await queue.join()

        for _ in workers:
            queue.put_nowait((None, None))

        await asyncio.gather(*workers)

        wb.save(EXCEL_FILE)

        await browser.close()

    print("\nScraping Complete")


asyncio.run(main())