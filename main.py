import re
import io
import os
import traceback
import zipfile
import inspect
from collections import defaultdict
from typing import Dict
from fastapi import FastAPI, UploadFile, File

if not hasattr(inspect, "getargspec"):

    def _compat_getargspec(func):
        spec = inspect.getfullargspec(func)
        return (spec.args, spec.varargs, spec.varkw, spec.defaults)

    inspect.getargspec = _compat_getargspec

import pymorphy2

app = FastAPI()

_morph = None

REPORTS_DIR = "reports"
os.makedirs(REPORTS_DIR, exist_ok=True)


def get_morph():
    global _morph
    if _morph is None:
        _morph = pymorphy2.MorphAnalyzer()
    return _morph


def clean_word(word: str) -> str:
    """Убирает пунктуацию из слова"""
    return re.sub(r"[^\w\-]", "", word, flags=re.UNICODE)


def get_lemma(word: str) -> str:
    """Получает лемму (начальную форму) слова"""
    if not word:
        return ""

    morph = get_morph()
    parsed = morph.parse(word)[0]
    return parsed.normal_form.lower()


def process_line(line: str) -> Dict[str, int]:
    """Разбирает строку и возвращает словарь {лемма: кол-во}"""
    words = line.split()
    lemma_counts = defaultdict(int)

    for word in words:
        cleaned = clean_word(word)
        if cleaned:
            lemma = get_lemma(cleaned)
            if lemma:
                lemma_counts[lemma] += 1

    return dict(lemma_counts)


def escape_xml(text: str) -> str:
    """Экранирует специальные символы для XML"""
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def create_xlsx_bytes(data: list) -> bytes:
    """Создаёт XLSX файл в памяти"""
    sheet_content = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    sheet_content += (
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    )
    sheet_content += "<sheetData>"

    sheet_content += '<row r="1">'
    sheet_content += '<c r="A1" t="inlineStr"><is><t>Словоформа</t></is></c>'
    sheet_content += '<c r="B1" t="inlineStr"><is><t>Кол-во в документе</t></is></c>'
    sheet_content += (
        '<c r="C1" t="inlineStr"><is><t>Кол-во в каждой строке</t></is></c>'
    )
    sheet_content += "</row>"

    for row_idx, (lemma, global_count, line_counts_str) in enumerate(data, start=2):
        sheet_content += f'<row r="{row_idx}">'
        sheet_content += (
            f'<c r="A{row_idx}" t="inlineStr"><is><t>{escape_xml(lemma)}</t></is></c>'
        )
        sheet_content += f'<c r="B{row_idx}" t="n"><v>{global_count}</v></c>'
        sheet_content += f'<c r="C{row_idx}" t="inlineStr"><is><t>{escape_xml(line_counts_str)}</t></is></c>'
        sheet_content += "</row>"

    sheet_content += "</sheetData></worksheet>"

    workbook_content = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Статистика" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"""

    rels_content = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""

    styles_content = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font/></fonts>
  <fills count="2"><fill/><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>"""

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zipf:
        zipf.writestr("[Content_Types].xml", content_types)
        zipf.writestr(
            "_rels/.rels",
            """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>""",
        )
        zipf.writestr("xl/workbook.xml", workbook_content)
        zipf.writestr("xl/_rels/workbook.xml.rels", rels_content)
        zipf.writestr("xl/worksheets/sheet1.xml", sheet_content)
        zipf.writestr("xl/styles.xml", styles_content)

    return zip_buffer.getvalue()


def save_xlsx_to_disk(data: list, filename: str) -> str:
    """Сохраняет XLSX файл на диск"""
    xlsx_bytes = create_xlsx_bytes(data)
    filepath = os.path.join(REPORTS_DIR, filename)

    with open(filepath, "wb") as f:
        f.write(xlsx_bytes)

    return filepath


@app.post("/public/report/export")
async def export_report(file: UploadFile = File(...)):
    """
    Анализирует текстовый файл и создаёт XLSX с частотной статистикой.
    """
    try:
        global_stats: Dict[str, int] = defaultdict(int)

        line_stats: Dict[str, Dict[int, int]] = defaultdict(dict)

        line_number = 0
        buffer = ""

        while True:
            chunk = await file.read(1024 * 1024)

            if not chunk:
                if buffer.strip():
                    lemma_counts = process_line(buffer.strip())
                    for lemma, count in lemma_counts.items():
                        global_stats[lemma] += count
                        line_stats[lemma][line_number] = count
                    line_number += 1
                break

            try:
                text = chunk.decode("utf-8", errors="ignore")
            except Exception:
                text = chunk.decode("cp1251", errors="ignore")

            text = buffer + text
            lines = text.split("\n")
            buffer = lines[-1]

            for raw_line in lines[:-1]:
                raw_line = raw_line.strip()
                if not raw_line:
                    continue

                lemma_counts = process_line(raw_line)

                for lemma, count in lemma_counts.items():
                    global_stats[lemma] += count
                    line_stats[lemma][line_number] = count

                line_number += 1

        data = []
        for lemma in sorted(global_stats.keys()):
            line_counts = []
            for line_idx in range(line_number):
                count = line_stats[lemma].get(line_idx, 0)
                line_counts.append(str(count))

            data.append((lemma, global_stats[lemma], ",".join(line_counts)))

        original_filename = file.filename or "report"
        base_name = os.path.splitext(original_filename)[0]
        output_filename = f"{base_name}_report_{line_number}_lines.xlsx"

        filepath = save_xlsx_to_disk(data, output_filename)

        return {
            "status": "success",
            "message": "Отчет успешно сохранен",
            "file_path": filepath,
            "file_name": output_filename,
            "total_lines": line_number,
            "unique_lemmas": len(global_stats),
        }

    except Exception as e:
        traceback.print_exc()
        return {"status": "error", "error": f"{type(e).__name__}: {str(e)}"}


@app.get("/health")
def health_check():
    """Проверка работы приложения"""
    return {"status": "ok"}


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8000)
