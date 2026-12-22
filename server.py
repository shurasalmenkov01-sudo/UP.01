import os
import uuid
import tempfile
from datetime import date, datetime
from typing import Optional

import openpyxl
from docx import Document
from fastapi import (FastAPI, Depends, HTTPException, Query,
                     UploadFile, File, BackgroundTasks)
from fastapi.responses import FileResponse
from sqlalchemy.exc import IntegrityError
from sqlalchemy.orm import Session
from sqlalchemy import func

from database import DatabaseManager
from models import Exhibit, Hall, Pass
from reports import ReportBuilder

app = FastAPI(title="Museum Electronic Passes API", version="1.0.0")
db_manager = DatabaseManager()

TEMPLATE_DIR = "templates"
TEMPLATE_PATH = os.path.join(TEMPLATE_DIR, "pass_template.docx")


@app.get("/")
def serve_ui():
    if not os.path.exists("index.html"):
        raise HTTPException(status_code=404, detail="Файл index.html не найден")
    return FileResponse("index.html")


def ensure_pass_template(template_path: str = TEMPLATE_PATH):
    os.makedirs(os.path.dirname(template_path), exist_ok=True)
    if not os.path.exists(template_path):
        doc = Document()
        doc.add_heading("ЭЛЕКТРОННЫЙ АБОНЕМЕНТ МУЗЕЯ", level=1)
        doc.add_paragraph("Код абонемента: {{CODE}}")
        doc.add_paragraph("Владелец: {{VISITOR}}")
        doc.add_paragraph("Категория: {{CATEGORY}}")
        doc.add_paragraph("Зал экспозиции: {{HALL}}")
        doc.add_paragraph("Действителен до: {{VALID}}")
        doc.add_paragraph("Остаток посещений: {{VISITS}}")
        doc.save(template_path)


def _remove_file(path: str):
    try: os.remove(path)
    except OSError: pass


def _generate_pass_code() -> str:
    return f"AB-{datetime.now():%Y%m%d%H%M%S}-{uuid.uuid4().hex[:4].upper()}"


@app.get("/api/halls")
def get_halls(db: Session = Depends(db_manager.get_session)):
    halls = db.query(Hall).all()
    result = []
    for h in halls:
        ex_count = db.query(func.count(Exhibit.id)).filter(Exhibit.hall_id == h.id).scalar()
        result.append({
            "id": h.id, "hall_number": h.hall_number, "title": h.title,
            "floor": h.floor, "capacity": h.capacity, "is_open": h.is_open,
            "exhibits_count": ex_count
        })
    return result


@app.post("/api/halls", status_code=201)
def create_hall(hall_data: dict, db: Session = Depends(db_manager.get_session)):
    new_hall = Hall(
        hall_number=str(hall_data["hall_number"]).strip(),
        title=str(hall_data["title"]).strip(),
        floor=int(hall_data.get("floor", 1)),
        capacity=int(hall_data.get("capacity", 30)),
        is_open=bool(hall_data.get("is_open", True)),
    )
    db.add(new_hall)
    try: db.commit()
    except IntegrityError:
        db.rollback()
        raise HTTPException(status_code=409, detail="Зал уже существует")
    db.refresh(new_hall)
    return new_hall


@app.delete("/api/halls/{hall_id}")
def delete_hall(hall_id: int, db: Session = Depends(db_manager.get_session)):
    hall = db.query(Hall).filter(Hall.id == hall_id).first()
    if not hall: raise HTTPException(404, "Зал не найден")
    db.delete(hall)
    db.commit()
    return {"status": "deleted"}


@app.get("/api/exhibits")
def get_exhibits(search: Optional[str] = Query(None), hall_id: Optional[int] = Query(None), db: Session = Depends(db_manager.get_session)):
    query = db.query(Exhibit)
    if hall_id: query = query.filter(Exhibit.hall_id == hall_id)
    if search:
        pattern = f"%{search}%"
        query = query.filter((Exhibit.name.ilike(pattern)) | (func.coalesce(Exhibit.author, "").ilike(pattern)))
    return query.all()


@app.post("/api/exhibits", status_code=201)
def create_exhibit(ex_data: dict, db: Session = Depends(db_manager.get_session)):
    new_ex = Exhibit(
        inv_number=str(ex_data["inv_number"]).strip(),
        name=str(ex_data["name"]).strip(),
        author=(ex_data.get("author") or "").strip(),
        creation_year=(ex_data.get("creation_year") or "").strip(),
        hall_id=int(ex_data["hall_id"]),
        description=(ex_data.get("description") or "").strip(),
    )
    db.add(new_ex)
    try: db.commit()
    except IntegrityError:
        db.rollback()
        raise HTTPException(409, "Экспонат с таким инв. номером уже существует")
    db.refresh(new_ex)
    return new_ex


@app.delete("/api/exhibits/{exhibit_id}")
def delete_exhibit(exhibit_id: int, db: Session = Depends(db_manager.get_session)):
    item = db.query(Exhibit).filter(Exhibit.id == exhibit_id).first()
    if not item: raise HTTPException(404, "Экспонат не найден")
    db.delete(item)
    db.commit()
    return {"status": "deleted"}


@app.post("/api/exhibits/import")
def import_exhibits(file: UploadFile = File(...), db: Session = Depends(db_manager.get_session)):
    try: wb = openpyxl.load_workbook(file.file)
    except Exception: raise HTTPException(400, "Не удалось прочитать Excel")
    ws = wb.active
    default_hall = db.query(Hall).order_by(Hall.id).first()
    default_hall_id = default_hall.id if default_hall else None
    added, skipped = 0, 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0] or not row[1]: continue
        inv_num = str(row[0]).strip()
        if db.query(Exhibit).filter(Exhibit.inv_number == inv_num).first():
            skipped += 1; continue
        hall_id = default_hall_id
        if len(row) > 4 and row[4]:
            try: hall_id = int(row[4])
            except: pass
        if hall_id is None: skipped += 1; continue
        db.add(Exhibit(
            inv_number=inv_num, name=str(row[1]).strip(),
            author=str(row[2]).strip() if len(row) > 2 and row[2] else "",
            creation_year=str(row[3]).strip() if len(row) > 3 and row[3] else "",
            hall_id=hall_id, description=str(row[5]).strip() if len(row) > 5 and row[5] else ""
        ))
        added += 1
    db.commit()
    return {"imported": added, "skipped": skipped}


@app.get("/api/passes")
def get_passes(db: Session = Depends(db_manager.get_session)):
    return db.query(Pass).all()


@app.post("/api/passes", status_code=201)
def create_pass(pass_data: dict, db: Session = Depends(db_manager.get_session)):
    try: valid_dt = datetime.strptime(pass_data["valid_until"], "%Y-%m-%d").date()
    except: raise HTTPException(400, "Некорректная дата")
    code = pass_data.get("pass_code") or _generate_pass_code()
    new_pass = Pass(
        pass_code=code, visitor_name=str(pass_data["visitor_name"]).strip(),
        category=pass_data.get("category", "Стандартный"),
        hall_id=int(pass_data["hall_id"]), issue_date=date.today(),
        valid_until=valid_dt, visits_left=int(pass_data.get("visits_left", 5)),
        price=float(pass_data.get("price", 1500.0)),
    )
    db.add(new_pass)
    try: db.commit()
    except IntegrityError:
        db.rollback()
        raise HTTPException(409, "Не удалось создать абонемент")
    db.refresh(new_pass)
    return new_pass


@app.put("/api/passes/{pass_id}/checkin")
def register_visit(pass_id: int, db: Session = Depends(db_manager.get_session)):
    record = db.query(Pass).filter(Pass.id == pass_id).first()
    if not record: raise HTTPException(404, "Абонемент не найден")
    if record.valid_until < date.today(): raise HTTPException(400, "Срок истёк")
    if record.visits_left <= 0: raise HTTPException(400, "Лимит исчерпан")
    record.visits_left -= 1
    db.commit()
    return {"id": record.id, "visits_left": record.visits_left}


@app.delete("/api/passes/{pass_id}")
def delete_pass(pass_id: int, db: Session = Depends(db_manager.get_session)):
    record = db.query(Pass).filter(Pass.id == pass_id).first()
    if not record: raise HTTPException(404, "Абонемент не найден")
    db.delete(record)
    db.commit()
    return {"status": "deleted"}


@app.get("/api/reports/pass/{pass_id}")
def report_pass_docx(pass_id: int, background: BackgroundTasks, db: Session = Depends(db_manager.get_session)):
    record = db.query(Pass).filter(Pass.id == pass_id).first()
    if not record: raise HTTPException(404, "Абонемент не найден")
    hall = db.query(Hall).filter(Hall.id == record.hall_id).first()
    hall_title = f"{hall.hall_number} — {hall.title}" if hall else f"Зал №{record.hall_id}"
    ensure_pass_template(TEMPLATE_PATH)
    tmp_path = os.path.join(tempfile.gettempdir(), f"pass_{pass_id}_{uuid.uuid4().hex[:6]}.docx")
    ReportBuilder.export_pass_docx(record, hall_title, tmp_path, template_path=TEMPLATE_PATH)
    background.add_task(_remove_file, tmp_path)
    return FileResponse(tmp_path, filename=f"Abonement_{record.pass_code}.docx")


@app.get("/api/reports/stats")
def report_stats_xlsx(background: BackgroundTasks, db: Session = Depends(db_manager.get_session)):
    exhibits = db.query(Exhibit).all()
    stats_rows = [{
        "id": ex.id, "inv_number": ex.inv_number, "name": ex.name,
        "author": ex.author, "creation_year": ex.creation_year, "hall_id": ex.hall_id
    } for ex in exhibits]
    tmp_path = os.path.join(tempfile.gettempdir(), f"stats_{uuid.uuid4().hex[:6]}.xlsx")
    ReportBuilder.export_stats_xlsx(stats_rows, tmp_path)
    background.add_task(_remove_file, tmp_path)
    return FileResponse(tmp_path, filename="Katalog_eksponatov.xlsx")


@app.get("/api/reports/excursion/{hall_id}")
def report_excursion_pdf(hall_id: int, background: BackgroundTasks, db: Session = Depends(db_manager.get_session)):
    hall = db.query(Hall).filter(Hall.id == hall_id).first()
    if not hall: raise HTTPException(404, "Зал не найден")
    exhibits = db.query(Exhibit).filter(Exhibit.hall_id == hall_id).all()
    tmp_path = os.path.join(tempfile.gettempdir(), f"excursion_{hall_id}_{uuid.uuid4().hex[:6]}.pdf")
    ReportBuilder.export_excursion_pdf(f"{hall.hall_number} — {hall.title}", exhibits, tmp_path)
    background.add_task(_remove_file, tmp_path)
    return FileResponse(tmp_path, filename=f"Akt_inventarizacii_{hall_id}.pdf")