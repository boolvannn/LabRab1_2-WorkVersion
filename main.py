from fastapi import FastAPI, Depends, HTTPException, status, Body
from fastapi.responses import FileResponse
from fastapi import UploadFile, File
from fastapi.middleware.cors import CORSMiddleware  # ← ДОБАВЬ ЭТО
from sqlalchemy.orm import Session
from db import SessionLocal, engine, Base
import models, schemas
from typing import List
from uuid import UUID
import os
import pandas as pd
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from io import BytesIO
from datetime import datetime

# создаём таблицы в базе, если их нет
Base.metadata.create_all(bind=engine)

app = FastAPI()

# === ДОБАВЬ CORS ДЛЯ ОБХОДА ОШИБКИ 401 ===
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# === Настройки экспорта ===
EXPORT_DIR = "exports"
os.makedirs(EXPORT_DIR, exist_ok=True)

# зависимость для БД
def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()

@app.get("/")
async def root():
    return FileResponse("public/index.html")

# === CRUD ===
@app.get("/api/records", response_model=List[schemas.Record])
def get_records(db: Session = Depends(get_db)):
    return db.query(models.SportRecord).all()

@app.get("/api/records/{id}", response_model=schemas.Record)
def get_record(id: UUID, db: Session = Depends(get_db)):
    rec = db.query(models.SportRecord).filter(models.SportRecord.id == id).first()
    if rec is None:
        raise HTTPException(status_code=404, detail="Запись не найдена")
    return rec

@app.post("/api/records", response_model=schemas.Record, status_code=status.HTTP_201_CREATED)
def create_record(data: schemas.RecordCreate, db: Session = Depends(get_db)):
    rec = models.SportRecord(**data.dict())
    db.add(rec)
    db.commit()
    db.refresh(rec)
    return rec

@app.put("/api/records", response_model=schemas.Record)
def update_record(data: schemas.RecordUpdate = Body(...), db: Session = Depends(get_db)):
    rec = db.query(models.SportRecord).filter(models.SportRecord.id == data.id).first()
    if rec is None:
        raise HTTPException(status_code=404, detail="Запись не найдена")
    for k, v in data.dict().items():
        if k != "id":
            setattr(rec, k, v)
    db.commit()
    db.refresh(rec)
    return rec

@app.delete("/api/records/{id}", response_model=schemas.Record)
def delete_record(id: UUID, db: Session = Depends(get_db)):
    rec = db.query(models.SportRecord).filter(models.SportRecord.id == id).first()
    if rec is None:
        raise HTTPException(status_code=404, detail="Запись не найдена")
    db.delete(rec)
    db.commit()
    return rec


# === ЭКСПОРТ В EXCEL ===
@app.get("/api/export/excel")
def export_to_excel(db: Session = Depends(get_db)):
    from datetime import datetime
    import pandas as pd
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl import Workbook

    records = db.query(models.SportRecord).all()
    if not records:
        raise HTTPException(status_code=404, detail="Нет данных для выгрузки")

    # Подготовка данных
    data = [
        {
            "Вид спорта": r.sport,
            "ФИО спортсмена": r.athlete,
            "Единица измерения": r.unit or "",
            "Мировой рекорд": r.record or "",
            "Дата рекорда": r.record_date.strftime("%d.%m.%Y") if r.record_date else ""
        }
        for r in records
    ]
    df = pd.DataFrame(data)

    # Имя файла
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"records_official_{ts}.xlsx"
    file_path = os.path.join(EXPORT_DIR, filename)

    # Создаём книгу и лист
    wb = Workbook()
    ws = wb.active
    ws.title = "Реестр рекордов"

    # Параметры печати/страницы
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.oddFooter.center.text = "&P / &N"  # страница / всего
    ws.oddFooter.right.text = f"Сформировано: {datetime.now():%d.%m.%Y}"

    # Шапка документа (официальный вид)
    org = "Наименование организации: ____________________________"
    dept = "Подразделение: _______________________________________"
    title = "СПИСОК СПОРТИВНЫХ РЕКОРДОВ"
    formed = f"Дата формирования: {datetime.now():%d.%m.%Y}"

    ws.merge_cells("A1:E1")
    ws.merge_cells("A2:E2")
    ws.merge_cells("A3:E3")
    ws.merge_cells("A4:E4")

    ws["A1"] = org
    ws["A2"] = dept
    ws["A3"] = title
    ws["A4"] = formed

    ws["A1"].font = Font(size=11)
    ws["A2"].font = Font(size=11)
    ws["A3"].font = Font(size=15, bold=True)
    ws["A4"].font = Font(size=10, italic=True)

    ws["A1"].alignment = Alignment(horizontal="left")
    ws["A2"].alignment = Alignment(horizontal="left")
    ws["A3"].alignment = Alignment(horizontal="center")
    ws["A4"].alignment = Alignment(horizontal="right")

    # Отступ перед таблицей
    start_row = 6  # заголовок таблицы пойдёт в 6 строку

    # Выгружаем DataFrame на лист
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=col_name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.fill = PatternFill("solid", fgColor="4472C4")  # синий цвет

    # Данные
    for r_idx, row in enumerate(df.itertuples(index=False), start=start_row + 1):
        for c_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            cell.alignment = Alignment(horizontal="center", vertical="center")

    last_row = start_row + 1 + len(df)
    last_col = df.shape[1]

    # Табличный стиль (Excel Table)
    table_ref = f"A{start_row}:%s{last_row}" % get_column_letter(last_col)
    table = Table(displayName="RecordsTable", ref=table_ref)
    style = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )
    table.tableStyleInfo = style
    ws.add_table(table)

    # Рамка по таблице
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for r in range(start_row, last_row + 0):
        for c in range(1, last_col + 1):
            ws.cell(row=r, column=c).border = border

    # Автоподбор ширины колонок (по максимальной длине содержимого)
    for c in range(1, last_col + 1):
        letter = get_column_letter(c)
        max_len = len(str(ws.cell(row=start_row, column=c).value or ""))
        for r in range(start_row + 1, last_row + 1):
            v = ws.cell(row=r, column=c).value
            try:
                l = len(str(v))
            except Exception:
                l = 10
            if l > max_len:
                max_len = l
        ws.column_dimensions[letter].width = min(max(12, max_len + 2), 45)

    # Заморозка панели (чтобы заголовок оставался видимым)
    # ws.freeze_panes = ws[f"A{start_row+1}"]

    # Блок подписи и даты
    sign_row = last_row + 3
    ws.merge_cells(start_row=sign_row, start_column=1, end_row=sign_row, end_column=5)
    ws.merge_cells(start_row=sign_row + 1, start_column=1, end_row=sign_row + 1, end_column=5)

    ws.cell(row=sign_row, column=1).value = "Ответственное лицо: ____________________________    Подпись: ____________"
    ws.cell(row=sign_row + 1, column=1).value = "Дата: «____» ________________ 20____ г."
    ws.cell(row=sign_row, column=1).alignment = Alignment(horizontal="left")
    ws.cell(row=sign_row + 1, column=1).alignment = Alignment(horizontal="left")
    ws.cell(row=sign_row, column=1).font = Font(size=11)
    ws.cell(row=sign_row + 1, column=1).font = Font(size=11)

    # Служебная приписка (ещё один официальный штрих)
    note_row = sign_row + 3
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=5)
    ws.cell(row=note_row, column=1).value = "Примечание: документ сформирован автоматически из информационной системы. При использовании ссылаться на источник."
    ws.cell(row=note_row, column=1).alignment = Alignment(horizontal="left")
    ws.cell(row=note_row, column=1).font = Font(size=9, italic=True)

    # Сохраняем
    wb.save(file_path)

    return FileResponse(
        file_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=filename,
    )


# === ЭКСПОРТ В WORD ===
@app.get("/api/export/word")
def export_to_word(db: Session = Depends(get_db)):
    from datetime import datetime

    records = db.query(models.SportRecord).all()
    if not records:
        raise HTTPException(status_code=404, detail="Нет данных для выгрузки")

    doc = Document()

    # === Заголовок ===
    title = doc.add_paragraph("СПИСОК СПОРТИВНЫХ РЕКОРДОВ")
    title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run = title.runs[0]
    run.bold = True
    run.font.size = Pt(16)

    # === Дата формирования ===
    date_str = datetime.now().strftime("%d.%m.%Y")
    date_paragraph = doc.add_paragraph(f"Дата формирования документа: {date_str}")
    date_paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    date_paragraph.runs[0].font.size = Pt(10)

    doc.add_paragraph()  # пустая строка

    # === Таблица ===
    table = doc.add_table(rows=1, cols=5)
    table.style = 'Table Grid'

    headers = ["Вид спорта", "ФИО спортсмена", "Единица измерения", "Мировой рекорд", "Дата рекорда"]
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].text = h
        p = hdr_cells[i].paragraphs[0]
        p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        run = p.runs[0]
        run.font.bold = True
        run.font.size = Pt(11)

    for r in records:
        row_cells = table.add_row().cells
        values = [
            r.sport,
            r.athlete,
            r.unit or "",
            r.record or "",
            r.record_date.strftime("%d.%m.%Y") if r.record_date else ""
        ]
        for i, val in enumerate(values):
            row_cells[i].text = val
            p = row_cells[i].paragraphs[0]
            p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            for run in p.runs:
                run.font.size = Pt(10)

    doc.add_paragraph()  # пустая строка
    doc.add_paragraph()

    # === Подпись и дата ===
    signature = doc.add_table(rows=2, cols=2)

    signature.cell(0, 0).text = "Подпись ответственного лица:"
    signature.cell(0, 1).text = "________________________"
    signature.cell(1, 0).text = "Дата подписи:"
    signature.cell(1, 1).text = "«____» __________ 20____ г."

    for row in signature.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
                for run in p.runs:
                    run.font.size = Pt(10)

    # === Генерация имени файла (уникального) ===
    filename = f"records_official_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    file_path = os.path.join(EXPORT_DIR, filename)
    doc.save(file_path)

    return FileResponse(
        file_path,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=filename,
    )

# === ИМПОРТ ИЗ EXCEL ===
# Ожидаемые заголовки, как экспорте
EXCEL_HEADERS_MAP = {
    "Вид спорта": "sport",
    "ФИО спортсмена": "athlete",
    "Единица измерения": "unit",
    "Мировой рекорд": "record",
    "Дата рекорда": "record_date",
}

REQUIRED_FIELDS = {"sport", "athlete"}  # необходимые поля

def _normalize_date(val):
    """Принимает дату в форматах dd.mm.yyyy / yyyy-mm-dd / excel date, возвращает date или None."""
    if pd.isna(val) or val == "":
        return None
    # pandas уже прочитает excel-дату как Timestamp/datetime
    if isinstance(val, (pd.Timestamp, datetime)):
        return val.date()
    s = str(val).strip()
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y.%m.%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    # крайний случай: pandas
    try:
        return pd.to_datetime(s, dayfirst=True, errors="coerce").date()
    except Exception:
        return None

@app.post("/api/import/excel")
async def import_from_excel(
    file: UploadFile = File(..., description="Excel файл .xlsx, колонки как в экспорте"),
    db: Session = Depends(get_db),
    dedupe: bool = True,  # можно выключить дедупликацию
):
    # Проверка расширения
    if not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Загрузите файл формата .xlsx")

    raw = await file.read()
    try:
        df = pd.read_excel(BytesIO(raw), dtype=str)  # читаем как строки; дату разберём отдельно
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Не удалось прочитать Excel: {e}")

    # Проверка колонок (по отображаемым заголовкам)
    incoming_cols = [c.strip() for c in df.columns]
    missing = [h for h in EXCEL_HEADERS_MAP.keys() if h not in incoming_cols]
    if missing:
        raise HTTPException(
            status_code=400,
            detail=f"Не найдены обязательные колонки: {', '.join(missing)}"
        )

    # Переименуем колонки в имена модели
    df = df.rename(columns=EXCEL_HEADERS_MAP)

    # Обрежем пробелы в текстах
    for col in ["sport", "athlete", "unit", "record"]:
        if col in df.columns:
            df[col] = df[col].fillna("").astype(str).map(lambda s: s.strip())

    # Нормализуем дату
    if "record_date" in df.columns:
        df["record_date"] = df["record_date"].map(_normalize_date)
    else:
        df["record_date"] = None

    # Уберём полностью пустые строки по ключевым полям
    df = df[~(df["sport"].eq("") & df["athlete"].eq(""))].copy()

    total_rows = len(df)
    if total_rows == 0:
        raise HTTPException(status_code=400, detail="В файле нет данных для импорта")

    # Подготовим множество для дедупликации
    skipped_duplicates = 0
    if dedupe:
        existing = db.query(models.SportRecord).all()
        existing_keys = {
            (
                e.sport.strip().lower(),
                e.athlete.strip().lower(),
                (e.unit or "").strip().lower(),
                (e.record or "").strip().lower(),
                e.record_date,
            )
            for e in existing
        }
    else:
        existing_keys = set()

    to_insert = []
    skipped_empty = 0
    errors = 0

    for _, row in df.iterrows():
        sport = row.get("sport", "").strip()
        athlete = row.get("athlete", "").strip()
        unit = row.get("unit", "").strip() or None
        record = row.get("record", "").strip() or None
        rdate = row.get("record_date", None)

        # Валидация обязательных полей
        if not sport or not athlete:
            skipped_empty += 1
            continue

        key = (sport.lower(), athlete.lower(), (unit or "").lower(), (record or "").lower(), rdate)

        if dedupe and key in existing_keys:
            skipped_duplicates += 1
            continue

        try:
            to_insert.append(
                models.SportRecord(
                    sport=sport,
                    athlete=athlete,
                    unit=unit,
                    record=record,
                    record_date=rdate,
                )
            )
            if dedupe:
                existing_keys.add(key)
        except Exception:
            errors += 1

    # Вставка за одну транзакцию
    inserted = 0
    if to_insert:
        try:
            db.add_all(to_insert)
            db.commit()
            inserted = len(to_insert)
        except Exception as e:
            db.rollback()
            raise HTTPException(status_code=500, detail=f"Ошибка сохранения в БД: {e}")

    return {
        "status": "ok",
        "file": file.filename,
        "total_rows": int(total_rows),
        "inserted": int(inserted),
        "skipped_empty": int(skipped_empty),
        "skipped_duplicates": int(skipped_duplicates),
        "errors": int(errors),
    }