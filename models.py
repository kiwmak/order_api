from sqlalchemy import create_engine, Column, Integer, String, Float, Text, DateTime, Date, Boolean, CheckConstraint, inspect, text
from sqlalchemy.orm import declarative_base, sessionmaker
from datetime import datetime
import os

Base = declarative_base()

# DATABASE_URL:
#   - Local default: SQLite file data/orders.db
#   - Production (Supabase): postgresql+psycopg2://...
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()

if not DATABASE_URL:
    _base = os.path.dirname(os.path.abspath(__file__))
    _db_path = os.path.join(_base, "data", "orders.db")
    os.makedirs(os.path.dirname(_db_path), exist_ok=True)
    DATABASE_URL = f"sqlite:///{_db_path}"

connect_args = {}
engine_kwargs = {}

if DATABASE_URL.startswith("sqlite"):
    connect_args = {"check_same_thread": False}
elif DATABASE_URL.startswith("postgres"):
    if DATABASE_URL.startswith("postgres://"):
        DATABASE_URL = DATABASE_URL.replace("postgres://", "postgresql+psycopg2://", 1)
    elif DATABASE_URL.startswith("postgresql://") and "+psycopg2" not in DATABASE_URL:
        DATABASE_URL = DATABASE_URL.replace("postgresql://", "postgresql+psycopg2://", 1)
    if "sslmode" not in DATABASE_URL:
        sep = "&" if "?" in DATABASE_URL else "?"
        DATABASE_URL = f"{DATABASE_URL}{sep}sslmode=require"
    if ":6543" in DATABASE_URL:
        from sqlalchemy.pool import NullPool
        engine_kwargs["poolclass"] = NullPool
    else:
        engine_kwargs["pool_pre_ping"] = True
        engine_kwargs["pool_size"] = 5
        engine_kwargs["max_overflow"] = 10

engine = create_engine(DATABASE_URL, connect_args=connect_args, **engine_kwargs)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)


class OrderItem(Base):
    __tablename__ = "order_items"

    id = Column(Integer, primary_key=True, index=True)
    customer_name = Column(String(200))
    order_number = Column(String(100), index=True)
    order_date = Column(Date, nullable=True)
    delivery_date = Column(Date, nullable=True)
    customer_order_number = Column(String(100))
    product_image = Column(Text, nullable=True)  # path or data:image/...;base64,...
    item_code = Column(String(100), index=True)
    customer_item_code = Column(String(100))
    sub_item_code = Column(String(100))
    main_category = Column(String(100))
    sub_category = Column(String(100))
    description = Column(Text)
    container_size = Column(String(100))
    container_process = Column(String(100))
    container_color = Column(String(200))
    order_qty = Column(Integer)
    retail_pack_rate = Column(Integer)
    unit_qty = Column(Integer)
    unit_wax_weight_g = Column(Float)
    fragrance_net_content_ml = Column(String(50))
    total_wax_weight_kg = Column(String(50))
    wax_material = Column(String(100))
    solid_or_bubble_wax = Column(String(50))
    wick_count = Column(Integer)
    wax_color = Column(String(50))
    lid_process = Column(String(100))
    fragrance_name = Column(String(200))
    fragrance_code = Column(String(200))
    fragrance_company = Column(String(100))
    fragrance_ratio = Column(Text)
    quality_requirement = Column(String(50))
    inspection_type = Column(String(100))
    inspection_requirement = Column(String(200))
    test_requirement = Column(String(200))
    sample_requirement = Column(String(200))
    salesperson = Column(String(100))
    remarks = Column(Text)
    packaging_detail = Column(Text)
    merchandiser = Column(String(100))
    outer_box_barcode = Column(String(100))
    outer_box_pack_rate = Column(Integer)
    inner_box_barcode = Column(String(100))
    retail_barcode = Column(String(100))
    imported_at = Column(DateTime, default=datetime.utcnow)
    source_file = Column(String(300), nullable=True)


class ScaleTicket(Base):
    __tablename__ = "scale_tickets"

    id = Column(Integer, primary_key=True, index=True)
    item_code = Column(String(100), nullable=False, index=True)
    order_number = Column(String(100), nullable=True)
    customer_name = Column(String(200), nullable=True)
    description = Column(Text, nullable=True)
    spout_count = Column(Integer, nullable=False)
    cup_min_g = Column(Integer, nullable=False)
    cup_max_g = Column(Integer, nullable=False)
    pour1_min_g = Column(Integer, nullable=False)
    pour1_max_g = Column(Integer, nullable=False)
    pour2_min_g = Column(Integer, nullable=False)
    pour2_max_g = Column(Integer, nullable=False)
    readings_json = Column(Text, nullable=False)
    average_wax_weight_g = Column(Float, nullable=False)
    notes = Column(Text, nullable=True)
    created_by = Column(String(100), nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow, nullable=False)


class IPQCTicket(Base):
    __tablename__ = "ipqc_ticket_records"

    id = Column(Integer, primary_key=True, index=True)
    item_id = Column(Integer, nullable=False, index=True)
    wick_count = Column(String(200), nullable=True)
    temperature = Column(String(200), nullable=True)
    candle_surface_height = Column(String(200), nullable=True)
    standard_wick_length = Column(String(200), nullable=True)
    created_by = Column(String(100), nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow, nullable=False)
    updated_by = Column(String(100), nullable=True)
    updated_at = Column(DateTime, default=datetime.utcnow, nullable=False)


class InspectionSchedule(Base):
    __tablename__ = "inspection_schedules"

    id = Column(Integer, primary_key=True, index=True)
    inspection_date = Column(Date, nullable=False, index=True)
    inspector = Column(String(100), nullable=False, index=True)
    order_numbers = Column(Text, nullable=False)
    notes = Column(Text, nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow, nullable=False)


class InspectionInspector(Base):
    __tablename__ = "inspection_inspectors"

    id = Column(Integer, primary_key=True, index=True)
    name = Column(String(100), nullable=False, unique=True, index=True)


class UserAccount(Base):
    __tablename__ = "user_accounts"
    __table_args__ = (
        CheckConstraint("role IN ('admin', 'staff', 'viewer')", name="ck_user_accounts_role"),
    )

    id = Column(Integer, primary_key=True, index=True)
    username = Column(String(100), unique=True, nullable=False, index=True)
    salt = Column(String(64), nullable=False)
    password_hash = Column(String(128), nullable=False)
    role = Column(String(20), nullable=False, default="viewer")
    is_active = Column(Boolean, nullable=False, default=True)
    created_at = Column(DateTime, default=datetime.utcnow, nullable=False)


def init_db():
    Base.metadata.create_all(bind=engine)
    with engine.begin() as conn:
        columns = {column["name"] for column in inspect(conn).get_columns("scale_tickets")}
        if "created_by" not in columns:
            conn.execute(text("ALTER TABLE scale_tickets ADD COLUMN created_by VARCHAR(100)"))
        inspector = inspect(conn)
        if "notes" not in {column["name"] for column in inspector.get_columns("inspection_schedules")}:
            conn.execute(text("ALTER TABLE inspection_schedules ADD COLUMN notes TEXT"))
        if inspector.has_table("ipqc_tickets"):
            legacy_columns = {column["name"] for column in inspector.get_columns("ipqc_tickets")}
            required_columns = {
                "item_id", "wick_count", "temperature", "candle_surface_height",
                "standard_wick_length", "updated_by", "updated_at",
            }
            if not required_columns.issubset(legacy_columns):
                raise RuntimeError("Legacy IPQC ticket table has an unexpected schema")
            legacy_tickets = conn.execute(text(
                "SELECT item_id, wick_count, temperature, candle_surface_height, "
                "standard_wick_length, updated_by, updated_at FROM ipqc_tickets"
            )).mappings()
            for ticket in legacy_tickets:
                exists = conn.execute(
                    text("SELECT id FROM ipqc_ticket_records WHERE item_id = :item_id LIMIT 1"),
                    {"item_id": ticket["item_id"]},
                ).first()
                if exists:
                    continue
                conn.execute(text(
                    "INSERT INTO ipqc_ticket_records "
                    "(item_id, wick_count, temperature, candle_surface_height, "
                    "standard_wick_length, created_by, created_at, updated_by, updated_at) "
                    "VALUES (:item_id, :wick_count, :temperature, :candle_surface_height, "
                    ":standard_wick_length, :updated_by, :updated_at, :updated_by, :updated_at)"
                ), dict(ticket))
            conn.execute(text("DROP TABLE ipqc_tickets"))
    db = SessionLocal()
    try:
        default_inspectors = ("BV", "HQTS", "Intertek", "Khách tự kiểm", "QIMA", "SGS", "TUV")
        for name in default_inspectors:
            if not db.query(InspectionInspector).filter(InspectionInspector.name == name).first():
                db.add(InspectionInspector(name=name))
        db.commit()
    except Exception:
        db.rollback()
        raise
    finally:
        db.close()
    # Ensure product_image can hold base64 data-URIs (Supabase may still be VARCHAR(500))
    try:
        url = str(engine.url)
        if "sqlite" not in url:
            with engine.begin() as conn:
                conn.execute(text(
                    "ALTER TABLE order_items ALTER COLUMN product_image TYPE TEXT"
                ))
            print("[models] product_image migrated to TEXT")
    except Exception as e:
        # Column already TEXT or table not ready — ignore
        print(f"[models] product_image migrate skip: {e}")


def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()
