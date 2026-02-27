#!/usr/bin/env python3
"""Scrape https://lihua.pro/catalog into an XLSX file (name + URL)."""

from __future__ import annotations

import argparse
import asyncio
import html
import zipfile
from pathlib import Path

from playwright.async_api import async_playwright


def excel_col(n: int) -> str:
    result = ""
    while n:
        n, r = divmod(n - 1, 26)
        result = chr(65 + r) + result
    return result


def write_xlsx(rows: list[tuple[str, str]], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(
            "[Content_Types].xml",
            """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>""",
        )
        z.writestr(
            "_rels/.rels",
            """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>""",
        )
        z.writestr(
            "docProps/core.xml",
            """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/"
                   xmlns:dcterms="http://purl.org/dc/terms/"
                   xmlns:dcmitype="http://purl.org/dc/dcmitype/"
                   xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Lihua Catalog Export</dc:title>
  <dc:creator>Codex</dc:creator>
</cp:coreProperties>""",
        )
        z.writestr(
            "docProps/app.xml",
            """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
            xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Codex</Application>
</Properties>""",
        )
        z.writestr(
            "xl/workbook.xml",
            """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Catalog" sheetId="1" r:id="rId1"/></sheets>
</workbook>""",
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>""",
        )

        data = [("Название", "URL"), *rows]
        xml = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
            "<sheetData>",
        ]
        for r_i, row in enumerate(data, start=1):
            xml.append(f'<row r="{r_i}">')
            for c_i, value in enumerate(row, start=1):
                ref = f"{excel_col(c_i)}{r_i}"
                xml.append(
                    f'<c r="{ref}" t="inlineStr"><is><t>{html.escape(value)}</t></is></c>'
                )
            xml.append("</row>")
        xml.extend(["</sheetData>", "</worksheet>"])
        z.writestr("xl/worksheets/sheet1.xml", "\n".join(xml))


async def scrape_catalog(url: str) -> tuple[list[tuple[str, str]], int]:
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page = await browser.new_page()
        await page.goto(url, wait_until="networkidle", timeout=120_000)

        pagination_count = await page.evaluate(
            """() => Array.from(document.querySelectorAll('a[href]'))
                     .map(a => a.href)
                     .filter(h => /page=|\\/page\\//i.test(h)).length"""
        )

        rows = await page.evaluate(
            """() => {
                const anchors = Array.from(document.querySelectorAll('a[href*="/tproduct/"]'));
                const items = [];
                for (const a of anchors) {
                    const url = a.href;
                    const parent = a.closest('.js-store-grid-cont__item,.js-store-product,.js-product,.t-store__card,.t-store__card__wrapper') || a.parentElement;
                    let name = '';
                    if (parent) {
                        const n = parent.querySelector('.js-store-prod-name,.js-product-name,.t-store__card__title,[itemprop="name"]');
                        if (n) name = (n.textContent || '').trim();
                    }
                    if (!name) name = (a.textContent || '').trim();
                    items.push([name, url]);
                }
                const seen = new Set();
                return items.filter(([name, url]) => {
                    if (!url || seen.has(url)) return false;
                    seen.add(url);
                    return true;
                });
            }"""
        )
        await browser.close()

    return [(name, link) for name, link in rows], pagination_count


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--url", default="https://lihua.pro/catalog")
    parser.add_argument("--output", default="flowers_catalog_lihua.xlsx")
    args = parser.parse_args()

    rows, pagination_count = asyncio.run(scrape_catalog(args.url))
    write_xlsx(rows, Path(args.output))

    print(f"Products: {len(rows)}")
    print(f"Pagination links found: {pagination_count}")
    print(f"Saved: {args.output}")


if __name__ == "__main__":
    main()
