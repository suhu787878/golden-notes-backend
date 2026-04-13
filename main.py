"""
Golden Notes — Sales Management System
Backend: FastAPI + SQLite
Run: uvicorn main:app --reload --port 8000
"""
from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from sqlalchemy import create_engine, Column, String, Float, Integer, DateTime, Text
from sqlalchemy.ext.declarative import declarative_base
from sqlalchemy.orm import sessionmaker, Session
from pydantic import BaseModel
from typing import Optional, List
from datetime import datetime
import uuid, json, io
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import os

# ══════════════════════════════════════
#  DATABASE SETUP
# ══════════════════════════════════════
DATABASE_URL = "sqlite:///./golden_notes.db"
engine = create_engine(DATABASE_URL, connect_args={"check_same_thread": False})
SessionLocal = sessionmaker(bind=engine)
Base = declarative_base()

class SaleModel(Base):
    __tablename__ = "sales"
    id = Column(String, primary_key=True, default=lambda: str(uuid.uuid4()))
    date = Column(String)
    product = Column(String)
    pos = Column(String)
    qty = Column(Float)
    price = Column(Float)
    total = Column(Float)
    status = Column(String, default="مكتمل")
    notes = Column(Text, default="")
    created_at = Column(String, default=lambda: datetime.now().isoformat())

class ExpenseModel(Base):
    __tablename__ = "expenses"
    id = Column(String, primary_key=True, default=lambda: str(uuid.uuid4()))
    date = Column(String)
    item = Column(String)
    category = Column(String)
    amount = Column(Float)
    notes = Column(Text, default="")
    created_at = Column(String, default=lambda: datetime.now().isoformat())

class InventoryModel(Base):
    __tablename__ = "inventory"
    id = Column(String, primary_key=True, default=lambda: str(uuid.uuid4()))
    product = Column(String, unique=True)
    unit = Column(String, default="وحدة")
    qty = Column(Float, default=0)
    cost = Column(Float, default=0)
    sell = Column(Float, default=0)

class InventoryMoveModel(Base):
    __tablename__ = "inv_moves"
    id = Column(String, primary_key=True, default=lambda: str(uuid.uuid4()))
    date = Column(String)
    product = Column(String)
    move_type = Column(String)
    qty = Column(Float)
    notes = Column(Text, default="")

class ProductModel(Base):
    __tablename__ = "products"
    id = Column(Integer, primary_key=True, autoincrement=True)
    name = Column(String, unique=True)
    unit = Column(String, default="قطعة")

class POSModel(Base):
    __tablename__ = "pos"
    id = Column(Integer, primary_key=True, autoincrement=True)
    name = Column(String, unique=True)
    loc = Column(String, default="")

class OwnerModel(Base):
    __tablename__ = "owners"
    id = Column(Integer, primary_key=True, autoincrement=True)
    name = Column(String, unique=True)
    pct = Column(Float)
    withdrawn = Column(Float, default=0)

class DistributionModel(Base):
    __tablename__ = "distributions"
    id = Column(String, primary_key=True, default=lambda: str(uuid.uuid4()))
    date = Column(String)
    owner = Column(String)
    amount = Column(Float)
    method = Column(String)
    notes = Column(Text, default="")

Base.metadata.create_all(bind=engine)

# Seed defaults
def seed_defaults():
    db = SessionLocal()
    try:
        if not db.query(ProductModel).first():
            db.add_all([
                ProductModel(name="منتج أ", unit="قطعة"),
                ProductModel(name="منتج ب", unit="قطعة"),
            ])
        if not db.query(POSModel).first():
            db.add_all([
                POSModel(name="الفرع الرئيسي", loc="المركز"),
                POSModel(name="المتجر الإلكتروني", loc="أونلاين"),
            ])
        if not db.query(OwnerModel).first():
            db.add_all([
                OwnerModel(name="المالك الأول", pct=60),
                OwnerModel(name="المالك الثاني", pct=40),
            ])
        db.commit()
    finally:
        db.close()

seed_defaults()

# ══════════════════════════════════════
#  FASTAPI APP
# ══════════════════════════════════════
app = FastAPI(title="Golden Notes API", version="1.0.0")

app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])

def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()

# ── Pydantic Schemas ──
class SaleCreate(BaseModel):
    date: str
    product: str
    pos: str
    qty: float
    price: float
    status: str = "مكتمل"
    notes: str = ""

class ExpenseCreate(BaseModel):
    date: str
    item: str
    category: str
    amount: float
    notes: str = ""

class InventoryUpdate(BaseModel):
    product: str
    qty: float
    cost: float
    sell: float
    unit: str = "وحدة"
    date: str
    notes: str = ""

class ProductCreate(BaseModel):
    name: str
    unit: str = "قطعة"

class POSCreate(BaseModel):
    name: str
    loc: str = ""

class OwnerCreate(BaseModel):
    name: str
    pct: float

class DistributionCreate(BaseModel):
    date: str
    owner: str
    amount: float
    method: str
    notes: str = ""

# ══════════════════════════════════════
#  ROUTES — SALES
# ══════════════════════════════════════
from fastapi import Depends

@app.get("/api/sales")
def get_sales(db: Session = Depends(get_db)):
    return db.query(SaleModel).order_by(SaleModel.date.desc()).all()

@app.post("/api/sales")
def create_sale(data: SaleCreate, db: Session = Depends(get_db)):
    total = round(data.qty * data.price, 3)
    sale = SaleModel(id=str(uuid.uuid4()), **data.dict(), total=total)
    db.add(sale)
    # Deduct inventory
    if data.status != "ملغي":
        inv = db.query(InventoryModel).filter_by(product=data.product).first()
        if inv:
            inv.qty = max(0, inv.qty - data.qty)
            db.add(InventoryMoveModel(
                id=str(uuid.uuid4()), date=data.date, product=data.product,
                move_type="خروج (مبيعات)", qty=data.qty, notes=f"مبيعة في {data.pos}"
            ))
    db.commit()
    return {"status": "ok", "id": sale.id}

@app.delete("/api/sales/{sale_id}")
def delete_sale(sale_id: str, db: Session = Depends(get_db)):
    s = db.query(SaleModel).get(sale_id)
    if not s: raise HTTPException(404, "not found")
    db.delete(s)
    db.commit()
    return {"status": "ok"}

# ══════════════════════════════════════
#  ROUTES — EXPENSES
# ══════════════════════════════════════
@app.get("/api/expenses")
def get_expenses(db: Session = Depends(get_db)):
    return db.query(ExpenseModel).order_by(ExpenseModel.date.desc()).all()

@app.post("/api/expenses")
def create_expense(data: ExpenseCreate, db: Session = Depends(get_db)):
    exp = ExpenseModel(id=str(uuid.uuid4()), **data.dict())
    db.add(exp)
    db.commit()
    return {"status": "ok"}

@app.delete("/api/expenses/{exp_id}")
def delete_expense(exp_id: str, db: Session = Depends(get_db)):
    e = db.query(ExpenseModel).get(exp_id)
    if not e: raise HTTPException(404, "not found")
    db.delete(e)
    db.commit()
    return {"status": "ok"}

# ══════════════════════════════════════
#  ROUTES — INVENTORY
# ══════════════════════════════════════
@app.get("/api/inventory")
def get_inventory(db: Session = Depends(get_db)):
    return db.query(InventoryModel).all()

@app.post("/api/inventory")
def update_inventory(data: InventoryUpdate, db: Session = Depends(get_db)):
    inv = db.query(InventoryModel).filter_by(product=data.product).first()
    if inv:
        inv.qty += data.qty
        inv.cost = data.cost
        inv.sell = data.sell
    else:
        inv = InventoryModel(id=str(uuid.uuid4()), product=data.product, unit=data.unit, qty=data.qty, cost=data.cost, sell=data.sell)
        db.add(inv)
    db.add(InventoryMoveModel(
        id=str(uuid.uuid4()), date=data.date, product=data.product,
        move_type="دخول", qty=data.qty, notes=data.notes
    ))
    db.commit()
    return {"status": "ok"}

@app.get("/api/inventory/moves")
def get_inv_moves(db: Session = Depends(get_db)):
    return db.query(InventoryMoveModel).order_by(InventoryMoveModel.date.desc()).all()

# ══════════════════════════════════════
#  ROUTES — PRODUCTS / POS
# ══════════════════════════════════════
@app.get("/api/products")
def get_products(db: Session = Depends(get_db)):
    return db.query(ProductModel).all()

@app.post("/api/products")
def create_product(data: ProductCreate, db: Session = Depends(get_db)):
    db.add(ProductModel(**data.dict()))
    db.commit()
    return {"status": "ok"}

@app.delete("/api/products/{pid}")
def delete_product(pid: int, db: Session = Depends(get_db)):
    p = db.query(ProductModel).get(pid)
    if p: db.delete(p); db.commit()
    return {"status": "ok"}

@app.get("/api/pos")
def get_pos(db: Session = Depends(get_db)):
    return db.query(POSModel).all()

@app.post("/api/pos")
def create_pos(data: POSCreate, db: Session = Depends(get_db)):
    db.add(POSModel(**data.dict()))
    db.commit()
    return {"status": "ok"}

@app.delete("/api/pos/{pid}")
def delete_pos(pid: int, db: Session = Depends(get_db)):
    p = db.query(POSModel).get(pid)
    if p: db.delete(p); db.commit()
    return {"status": "ok"}

# ══════════════════════════════════════
#  ROUTES — OWNERS
# ══════════════════════════════════════
@app.get("/api/owners")
def get_owners(db: Session = Depends(get_db)):
    return db.query(OwnerModel).all()

@app.post("/api/owners")
def create_owner(data: OwnerCreate, db: Session = Depends(get_db)):
    total = sum(o.pct for o in db.query(OwnerModel).all())
    if total + data.pct > 100:
        raise HTTPException(400, "مجموع النسب يتجاوز 100%")
    db.add(OwnerModel(**data.dict(), withdrawn=0))
    db.commit()
    return {"status": "ok"}

@app.delete("/api/owners/{oid}")
def delete_owner(oid: int, db: Session = Depends(get_db)):
    o = db.query(OwnerModel).get(oid)
    if o: db.delete(o); db.commit()
    return {"status": "ok"}

@app.get("/api/distributions")
def get_distributions(db: Session = Depends(get_db)):
    return db.query(DistributionModel).order_by(DistributionModel.date.desc()).all()

@app.post("/api/distributions")
def create_distribution(data: DistributionCreate, db: Session = Depends(get_db)):
    dist = DistributionModel(id=str(uuid.uuid4()), **data.dict())
    db.add(dist)
    owner = db.query(OwnerModel).filter_by(name=data.owner).first()
    if owner:
        owner.withdrawn = (owner.withdrawn or 0) + data.amount
    db.commit()
    return {"status": "ok"}

# ══════════════════════════════════════
#  ROUTES — DASHBOARD SUMMARY
# ══════════════════════════════════════
@app.get("/api/dashboard")
def get_dashboard(db: Session = Depends(get_db)):
    from datetime import date
    now = date.today()
    month_prefix = now.strftime("%Y-%m")
    year_prefix = str(now.year)

    all_sales = db.query(SaleModel).filter(SaleModel.status != "ملغي").all()
    month_sales = [s for s in all_sales if s.date and s.date.startswith(month_prefix)]
    all_exp = db.query(ExpenseModel).all()
    month_exp = [e for e in all_exp if e.date and e.date.startswith(month_prefix)]
    all_dist = db.query(DistributionModel).all()
    inv = db.query(InventoryModel).all()

    total_sales = sum(s.total or 0 for s in month_sales)
    total_exp = sum(e.amount or 0 for e in month_exp)
    all_sales_total = sum(s.total or 0 for s in all_sales)
    all_exp_total = sum(e.amount or 0 for e in all_exp)
    all_dist_total = sum(d.amount or 0 for d in all_dist)

    return {
        "monthly_sales": round(total_sales, 3),
        "monthly_expenses": round(total_exp, 3),
        "monthly_profit": round(total_sales - total_exp, 3),
        "cash_available": round(all_sales_total - all_exp_total - all_dist_total, 3),
        "inv_cost": round(sum(i.qty * i.cost for i in inv), 3),
        "inv_sell": round(sum(i.qty * i.sell for i in inv), 3),
        "inv_margin": round(sum(i.qty * (i.sell - i.cost) for i in inv), 3),
        "low_stock": len([i for i in inv if i.qty < 10]),
        "total_products": len(inv),
    }

# ══════════════════════════════════════
#  ROUTES — IMPORT EXCEL
# ══════════════════════════════════════
@app.post("/api/import")
async def import_excel(file: UploadFile = File(...), db: Session = Depends(get_db)):
    content = await file.read()
    try:
        xl = pd.ExcelFile(io.BytesIO(content))
    except Exception as e:
        raise HTTPException(400, f"خطأ في قراءة الملف: {str(e)}")

    imported = {"sales": 0, "expenses": 0, "inventory": 0}

    for sheet in xl.sheet_names:
        df = pd.read_excel(xl, sheet_name=sheet)
        lower = sheet.lower()

        if "sale" in lower or "مبيع" in lower:
            for _, row in df.iterrows():
                qty = float(row.get("Qty", row.get("الكمية", 0)) or 0)
                price = float(row.get("Price", row.get("السعر", 0)) or 0)
                db.add(SaleModel(
                    id=str(uuid.uuid4()),
                    date=str(row.get("Date", row.get("التاريخ", ""))),
                    product=str(row.get("Product", row.get("المنتج", ""))),
                    pos=str(row.get("POS", row.get("نقطة البيع", ""))),
                    qty=qty, price=price, total=round(qty*price,3),
                    status=str(row.get("Status", row.get("الحالة", "مكتمل"))),
                    notes=str(row.get("Notes", row.get("ملاحظات", "")) or "")
                ))
                imported["sales"] += 1

        elif "exp" in lower or "مصروف" in lower:
            for _, row in df.iterrows():
                db.add(ExpenseModel(
                    id=str(uuid.uuid4()),
                    date=str(row.get("Date", row.get("التاريخ", ""))),
                    item=str(row.get("Item", row.get("البند", ""))),
                    category=str(row.get("Category", row.get("التصنيف", "أخرى"))),
                    amount=float(row.get("Amount", row.get("المبلغ", 0)) or 0),
                    notes=str(row.get("Notes", row.get("ملاحظات", "")) or "")
                ))
                imported["expenses"] += 1

        elif "inv" in lower or "مخزون" in lower:
            for _, row in df.iterrows():
                product = str(row.get("Product", row.get("المنتج", "")))
                qty = float(row.get("Qty", row.get("الكمية", 0)) or 0)
                cost = float(row.get("Cost", row.get("التكلفة", 0)) or 0)
                sell = float(row.get("SellPrice", row.get("سعر البيع", 0)) or 0)
                inv = db.query(InventoryModel).filter_by(product=product).first()
                if inv:
                    inv.qty += qty
                    inv.cost = cost; inv.sell = sell
                else:
                    db.add(InventoryModel(id=str(uuid.uuid4()), product=product, qty=qty, cost=cost, sell=sell))
                imported["inventory"] += 1

    db.commit()
    return {"status": "ok", "imported": imported}

# ══════════════════════════════════════
#  ROUTES — EXPORT EXCEL
# ══════════════════════════════════════
@app.get("/api/export")
def export_excel(db: Session = Depends(get_db)):
    wb = openpyxl.Workbook()
    gold = "C9A84C"
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", start_color=gold)

    def add_sheet(wb, title, headers, rows):
        ws = wb.create_sheet(title)
        ws.append(headers)
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")
        for row in rows:
            ws.append(row)
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 18
        return ws

    sales_data = db.query(SaleModel).order_by(SaleModel.date.desc()).all()
    add_sheet(wb, "المبيعات",
        ["التاريخ","المنتج","نقطة البيع","الكمية","السعر","الإجمالي","الحالة","ملاحظات"],
        [[s.date,s.product,s.pos,s.qty,s.price,s.total,s.status,s.notes] for s in sales_data]
    )

    exp_data = db.query(ExpenseModel).order_by(ExpenseModel.date.desc()).all()
    add_sheet(wb, "المصروفات",
        ["التاريخ","البند","التصنيف","المبلغ","ملاحظات"],
        [[e.date,e.item,e.category,e.amount,e.notes] for e in exp_data]
    )

    inv_data = db.query(InventoryModel).all()
    add_sheet(wb, "المخزون",
        ["المنتج","الوحدة","الكمية","التكلفة","سعر البيع","هامش الربح"],
        [[i.product,i.unit,i.qty,i.cost,i.sell,round(i.sell-i.cost,3)] for i in inv_data]
    )

    del wb["Sheet"]
    path = "/tmp/golden_notes_export.xlsx"
    wb.save(path)
    return FileResponse(path, filename="golden-notes-export.xlsx", media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ══════════════════════════════════════
#  SERVE FRONTEND
# ══════════════════════════════════════
app.mount("/static", StaticFiles(directory="frontend/static"), name="static")

@app.get("/")
def serve_app():
    return FileResponse("frontend/index.html")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("main:app", host="0.0.0.0", port=8000, reload=True)
