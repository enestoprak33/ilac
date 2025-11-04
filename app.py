# --- 1. Importlar ---
# Flask and Extensions
from flask import Flask, render_template, request, redirect, url_for, flash, jsonify, send_file
from flask_login import LoginManager, login_user, logout_user, login_required, current_user

# Database Models
from models import (
    db, User, UserRole, Branch, Warehouse, Product, Stock,
    Request, RequestItem, Consumption, ConsumptionItem, Status,
    Tedarikci, CariKart, StokGiris, StokGirisItem, CariTip,
    WarehouseType, ActivityLog, LogActionType,
    # --- YENİ SAYIM MODELLERİ ---
    StockCount, StockCountItem, SayimStatus,
)

# Werkzeug Utilities
from werkzeug.security import generate_password_hash
from werkzeug.utils import secure_filename

# Standard Libraries
import os
import io
import random
import string
import json
import socket
import sys
import traceback
from datetime import datetime, date, timedelta
from decimal import Decimal
import pytz

# ReportLab (for PDFs)
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4, A5
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# SQLAlchemy Core & ORM
from sqlalchemy import func, or_, distinct, desc, literal_column, select
from sqlalchemy.orm import joinedload
# Optional Libraries (Import Handling Included)
try:
    import barcode
    from barcode.writer import ImageWriter
    BARCODE_AVAILABLE = True
except ImportError:
    BARCODE_AVAILABLE = False
    print("Uyarı: python-barcode kütüphanesi kurulu değil. Barkod özellikleri devre dışı.")

try:
    import pandas as pd
    import openpyxl
    IMPORT_AVAILABLE = True
except ImportError:
    IMPORT_AVAILABLE = False
    print("Uyarı: pandas ve openpyxl kütüphaneleri kurulu değil. Stok Aktarma özelliği devre dışı.")


# --- 2. Sabitler ve Uygulama Kurulumu ---
PRIMARY_COLOR = (0.149, 0.722, 0.702)
SECONDARY_COLOR = (0.129, 0.588, 0.569)
LIGHT_COLOR = (0.85, 0.97, 0.96)
ACCENT_COLOR = (0.9, 0.95, 0.94)
TEXT_COLOR = (0.2, 0.2, 0.2)
LIGHT_TEXT = (0.5, 0.5, 0.5)

app = Flask(__name__)
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'medstock-secret-key-fallback-2024')
app.config['SQLALCHEMY_DATABASE_URI'] = os.environ.get('DATABASE_URL', 'sqlite:///medstock.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
UPLOAD_FOLDER = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads', 'invoices')
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

if not os.path.exists(UPLOAD_FOLDER):
    try:
        os.makedirs(UPLOAD_FOLDER)
    except OSError as e:
        print(f"Upload klasörü oluşturulamadı: {e}")

# --- 3. Veritabanı ve Login Yöneticisi Kurulumu ---
db.init_app(app)

login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = 'login'
login_manager.login_message = 'Bu sayfayı görüntülemek için lütfen giriş yapın.'
login_manager.login_message_category = 'warning'

@login_manager.user_loader
def load_user(user_id):
    try:
        return db.session.get(User, int(user_id))
    except Exception as e:
        print(f"Error loading user {user_id}: {e}")
        return None

# --- 4. Context Processor (Tüm Şablonlar için Global Değişkenler) ---
@app.context_processor
def inject_global_variables():
    """UserRole gibi değişkenleri tüm şablonlarda (base.html dahil) kullanılabilir yapar."""
    return dict(UserRole=UserRole, SayimStatus=SayimStatus)

# --- 5. Yardımcı Fonksiyonlar (Helpers) ---

def register_turkish_fonts():
    """PDF için Türkçe fontları (varsa Arial) kaydeder."""
    try:
        font_paths = [
            "C:/Windows/Fonts/arial.ttf",
            "/usr/share/fonts/truetype/msttcorefonts/Arial.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/freefont/FreeSans.ttf",
            "/Library/Fonts/Arial.ttf"
        ]
        registered = False
        font_name_registered = "Helvetica"
        for font_path in font_paths:
            if os.path.exists(font_path):
                font_name_from_file = os.path.splitext(os.path.basename(font_path))[0]
                if "arial" in font_name_from_file.lower(): font_name_registered = "Arial"
                elif "dejavusans" in font_name_from_file.lower(): font_name_registered = "DejaVuSans"
                elif "freesans" in font_name_from_file.lower(): font_name_registered = "FreeSans"
                else: font_name_registered = font_name_from_file

                pdfmetrics.registerFont(TTFont(font_name_registered, font_path))
                base_path = os.path.splitext(font_path)[0]
                variants = {'-Bold': ['bd', 'b', '_bold', '-Bold'], '-Italic': ['i', '_italic', '-Italic', 'oblique'], '-BoldItalic': ['bi', 'z', '_bold_italic', '-BoldItalic']}
                for suffix, patterns in variants.items():
                    variant_found = False
                    for pattern in patterns:
                        variant_path = base_path + pattern + ".ttf"
                        if os.path.exists(variant_path):
                            pdfmetrics.registerFont(TTFont(font_name_registered + suffix, variant_path))
                            variant_found = True
                            break
                    if suffix == '-Bold' and not variant_found:
                            pdfmetrics.registerFont(TTFont(font_name_registered + suffix, font_path))
                print(f"✓ PDF Font registered: {font_name_registered} ({font_path})")
                registered = True
                return font_name_registered
        if not registered: print("⚠ Turkish supported PDF font not found, using Helvetica.")
        return "Helvetica"
    except Exception as e:
        print(f"❌ PDF Font registration error: {e}")
        return "Helvetica"

AVAILABLE_PDF_FONT_NAME = register_turkish_fonts()

def get_available_font(bold=False, italic=False):
    base_font = AVAILABLE_PDF_FONT_NAME
    suffix = ""
    if bold: suffix += "-Bold"
    if italic: suffix += "-Italic"
    full_font_name = base_font + suffix
    registered_fonts = pdfmetrics.getRegisteredFontNames()
    if full_font_name in registered_fonts: return full_font_name
    elif bold and base_font + "-Bold" in registered_fonts: return base_font + "-Bold"
    elif italic and base_font + "-Italic" in registered_fonts: return base_font + "-Italic"
    else: return base_font

def safe_draw_string(canvas, x, y, text, font_name="Default", size=10):
    try:
        resolved_font_name = font_name
        is_bold = "-Bold" in font_name
        is_italic = "-Italic" in font_name
        if font_name.startswith("Default"):
            resolved_font_name = get_available_font(bold=is_bold, italic=is_italic)
        if text is None: text = ""
        text = str(text)
        canvas.setFont(resolved_font_name, size)
        canvas.drawString(x, y, text)
    except Exception as e:
        print(f"PDF Drawing Error ('{text}', Font: {resolved_font_name}): {e}")
        try:
            fallback_font = "Helvetica"
            if is_bold and is_italic: fallback_font = "Helvetica-BoldOblique"
            elif is_bold: fallback_font = "Helvetica-Bold"
            elif is_italic: fallback_font = "Helvetica-Oblique"
            canvas.setFont(fallback_font, size)
            canvas.drawString(x, y, text)
        except Exception as fallback_e:
            print(f"PDF Fallback Drawing Error: {fallback_e}")

# --- YENİ YARDIMCI FONKSİYON: UTC'den İstanbul Saatine Çevirme ---
def convert_to_istanbul(dt):
    """UTC datetime objesini Europe/Istanbul zaman dilimine dönüştürür."""
    if dt is None: return None
    # Eğer dt zaten yerelleştirilmemişse (genellikle veritabanından gelen), UTC olarak kabul et
    if dt.tzinfo is None or dt.tzinfo.utcoffet(dt) is None:
        utc_dt = pytz.utc.localize(dt)
    else:
        utc_dt = dt # Zaten yerelleştirilmişse kullan
    
    istanbul_tz = pytz.timezone('Europe/Istanbul')
    return utc_dt.astimezone(istanbul_tz)


def generate_request_no(): return f"TALEP-{datetime.now().strftime('%Y%m%d%H%M%S')}-{random.randint(100, 999)}"
def generate_consumption_no(): return f"TUKETIM-{datetime.now().strftime('%Y%m%d%H%M%S')}-{random.randint(100, 999)}"
def generate_fis_no(): return f"GIRIS-{datetime.now().strftime('%Y%m%d%H%M%S')}-{random.randint(100, 999)}"
def generate_count_no(): return f"SAYIM-{datetime.now().strftime('%Y%m%d%H%M%S')}-{random.randint(100, 999)}"



def get_user_warehouses():
    """Kullanıcının erişebileceği aktif depoları döndürür (Yeni Rollere Göre)."""
    if not current_user.is_authenticated: return []

    if current_user.role == UserRole.ADMIN:
        return Warehouse.query.filter_by(is_active=True).order_by(Warehouse.name).all()
    elif current_user.role == UserRole.ANA_DEPO:
        return Warehouse.query.filter_by(warehouse_type=WarehouseType.CENTRAL_MAIN, is_active=True).order_by(Warehouse.name).all()
    elif current_user.role == UserRole.SUBE_DEPO and current_user.branch_id:
        return Warehouse.query.filter(
            Warehouse.branch_id == current_user.branch_id,
            Warehouse.warehouse_type.in_([WarehouseType.BRANCH_MAIN, WarehouseType.CLINIC]),
            Warehouse.is_active == True
        ).order_by(Warehouse.name).all()
    elif current_user.role == UserRole.KLINIK and current_user.branch_id and current_user.warehouse_id:
        # KLINIK kullanıcısı sadece kendisine tanımlı depoya erişebilir
        return Warehouse.query.filter(
            Warehouse.id == current_user.warehouse_id,
            Warehouse.is_active == True
        ).order_by(Warehouse.name).all()
    else:
        return []

def can_access_warehouse(warehouse_id):
    """Kullanıcının belirli bir depoya erişip erişemeyeceğini kontrol eder."""
    if not current_user.is_authenticated: 
        return False
    
    # Admin tüm depoları görebilir (aktif olmayanlar dahil)
    if current_user.role == UserRole.ADMIN:
        warehouse = db.session.get(Warehouse, warehouse_id)
        return warehouse is not None  # Sadece var olması yeterli
    
    # Diğer kullanıcılar için mevcut kontroller
    warehouse = db.session.get(Warehouse, warehouse_id)
    if not warehouse or not warehouse.is_active: 
        return False
        
    accessible_ids = [w.id for w in get_user_warehouses()]
    return warehouse_id in accessible_ids

def log_activity(action_type: LogActionType, target_model: str = None, target_id: int = None, details: dict = None):
    """Sistem olaylarını veritabanına kaydeder."""
    try:
        log = ActivityLog(
            user_id=current_user.id if current_user.is_authenticated else None,
            action_type=action_type,
            target_model=target_model,
            target_id=target_id
        )
        if details:
            log.set_details(details)
        db.session.add(log)
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        print(f"!!! LOGGING ERROR ({action_type.value if action_type else 'N/A'}): {e}")
        traceback.print_exc()

# DÜZELTİLMİŞ FİLTRE: timezone argümanı yerine format dizesi geldiğinde, varsayılan değerleri korur.
def datetime_filter(value, timezone='Europe/Istanbul', format='%d.%m.%Y %H:%M'):
    """
    UTC olarak kaydedilmiş datetime objesini istenen saat dilimine dönüştürür.
    Varsayılan: Europe/Istanbul (Türkiye Saati)
    """
    if value is None:
        return "-"
    
    # KONTROL NOKTASI VE DÜZELTME: Eğer timezone stringi bir format dizesine benziyorsa, 
    # bu demektir ki kullanıcı filtreyi `| datetime('%format')` şeklinde çağırmıştır.
    if timezone.startswith('%'):
        format = timezone # Format dizesini format değişkenine aktar
        timezone = 'Europe/Istanbul' # timezone'u varsayılana geri çek
    
    # Değerin zaten yerelleştirilmediğinden emin olun (varsayılan: datetime.utcnow ile kaydedilir)
    if value.tzinfo is None or value.tzinfo.utcoffset(value) is None:
        # DB'den gelen UTC zamanını alır ve yerelleştirir
        utc = pytz.utc.localize(value)
    else:
        utc = value

    # Hedef zaman dilimine dönüştürür
    target_tz = pytz.timezone(timezone) # Burası artık sadece 'Europe/Istanbul' gibi geçerli bir dize alacak
    local_dt = utc.astimezone(target_tz)
    
    return local_dt.strftime(format)

# Filtreyi Flask uygulamasına kaydet
app.jinja_env.filters['datetime'] = datetime_filter

# PDF Çizim Fonksiyonları
def draw_pdf_header(p, title, subtitle):
    width, height = A4
    banner_height = 70
    p.setFillColorRGB(*PRIMARY_COLOR)
    p.rect(0, height - banner_height, width, banner_height, fill=1)
    p.setFillColorRGB(1, 1, 1)
    safe_draw_string(p, 40, height - 35, "ESNAN İTS", font_name="Default-Bold", size=18)
    p.setFont(get_available_font(bold=True), 16)
    p.drawCentredString(width/2, height - 40, title)
    p.setFont(get_available_font(), 10)
    p.drawCentredString(width/2, height - 60, subtitle)

def draw_pdf_footer(p):
    # DÜZELTME: PDF footer'da İstanbul saati kullanıldı.
    width, _ = A4
    footer_height = 30
    margin = 40
    p.setFillColorRGB(*PRIMARY_COLOR)
    p.rect(0, 0, width, footer_height, fill=1)
    p.setFillColorRGB(1, 1, 1)
    # convert_to_istanbul fonksiyonu kullanıldı
    safe_draw_string(p, margin, 10, f"Oluşturulma: {convert_to_istanbul(datetime.utcnow()).strftime('%d.%m.%Y %H:%M')}", font_name="Default", size=7)
    p.setFont(get_available_font(), 7)
    p.drawRightString(width - margin, 10, "ESNAN İlaç Takip Sistemi")

def draw_pdf_page_header(p, title, subtitle):
    width, height = A4
    draw_pdf_header(p, title, subtitle)
    return height - 120 # Başlıktan sonraki başlama Y koordinatı
# --- Basic Routes ---

@app.route('/')
def index():
    if current_user.is_authenticated:
        return redirect(url_for('dashboard'))
    return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    if current_user.is_authenticated:
        return redirect(url_for('dashboard'))
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        remember = request.form.get('remember') == 'on'

        user = User.query.filter(func.lower(User.username) == func.lower(username), User.is_active == True).first()

        if user and user.check_password(password):
            login_user(user, remember=remember)
            log_activity(LogActionType.LOGIN_SUCCESS, details={'username': user.username})
            flash('Başarıyla giriş yapıldı.', 'success')
            next_page = request.args.get('next')
            return redirect(next_page or url_for('dashboard'))
        else:
            flash('Kullanıcı adı veya şifre hatalı ya da hesap aktif değil.', 'danger')
    return render_template('login.html')

@app.route('/logout')
@login_required
def logout():
    username = current_user.username
    logout_user()
    flash('Başarıyla çıkış yapıldı.', 'info')
    log_activity(LogActionType.LOGOUT, details={'username': username})
    return redirect(url_for('login'))


@app.route('/dashboard')
@login_required
def dashboard():
    # ... (Dashboard rotası aynı kalır, çünkü tarih hesaplamaları date objeleri ile yapılır) ...
    # ROL KONTROLÜ (Enum üyesiyle karşılaştırma)
    if current_user.role in [UserRole.ADMIN, UserRole.ANA_DEPO]:
        # ... (ADMIN/ANA_DEPO KISMI AYNI KALACAK) ...
        # ... (Bu bölüm, maliyet hesaplaması gerektirmediği için değiştirilmedi) ...
        
        all_active_branches = Branch.query.filter_by(is_active=True).order_by(Branch.name).all()
        branches_dashboard, total_system_critical, total_system_expiring = [], 0, 0
        thirty_days_later, today = date.today() + timedelta(days=30), date.today()

        for branch in all_active_branches:
            warehouse_ids = [wh.id for wh in Warehouse.query.filter(
                Warehouse.branch_id == branch.id,
                Warehouse.warehouse_type.in_([WarehouseType.BRANCH_MAIN, WarehouseType.CLINIC]),
                Warehouse.is_active==True
            ).all()]
            bc_count, be_count, bts_items, ba_req = 0, 0, 0, 0
            if warehouse_ids:
                bc_count = db.session.query(func.count(Stock.id)).join(Product).filter(Stock.warehouse_id.in_(warehouse_ids), Stock.quantity <= Product.critical_stock, Stock.quantity > 0, Product.is_active == True).scalar() or 0
                be_count = db.session.query(func.count(Stock.id)).filter(Stock.warehouse_id.in_(warehouse_ids), Stock.expiry_date != None, Stock.expiry_date >= today, Stock.expiry_date <= thirty_days_later, Stock.quantity > 0).scalar() or 0
                bts_items = db.session.query(func.count(distinct(Stock.product_id))).filter(Stock.warehouse_id.in_(warehouse_ids), Stock.quantity > 0).scalar() or 0
                ba_req = Request.query.filter(Request.to_warehouse_id.in_(warehouse_ids), Request.status.in_([Status.PENDING, Status.APPROVED, Status.IN_TRANSFER])).count()
            total_system_critical += bc_count; total_system_expiring += be_count
            branches_dashboard.append({'branch_name': branch.name, 'total_products': bts_items, 'critical_stocks': bc_count, 'expiring_soon': be_count, 'active_requests': ba_req})

        main_wh_ids = [w.id for w in Warehouse.query.filter_by(warehouse_type=WarehouseType.CENTRAL_MAIN, is_active=True).all()]
        main_critical_list, main_expiring_list = [], []
        if main_wh_ids:
            main_critical_list = Stock.query.join(Product).filter(Stock.warehouse_id.in_(main_wh_ids), Stock.quantity <= Product.critical_stock, Product.is_active == True, Stock.quantity > 0).options(db.joinedload(Stock.warehouse), db.joinedload(Stock.product)).all()
            main_expiring_list = Stock.query.filter(Stock.warehouse_id.in_(main_wh_ids), Stock.expiry_date != None, Stock.expiry_date >= today, Stock.expiry_date <= thirty_days_later, Stock.quantity > 0).options(db.joinedload(Stock.warehouse), db.joinedload(Stock.product)).all()
            total_system_critical += len(main_critical_list); total_system_expiring += len(main_expiring_list)
            if main_expiring_list:
                for stock in main_expiring_list:
                    if stock.expiry_date:
                       stock.days_until_expiry = (stock.expiry_date - today).days
                    else:
                       stock.days_until_expiry = None

        total_stats = {'total_products': Product.query.filter_by(is_active=True).count(), 'total_requests': Request.query.count(), 'total_consumptions': Consumption.query.count(), 'critical_stocks': total_system_critical, 'expiring_soon': total_system_expiring}

        template = 'dashboard.html'
        if os.path.exists(os.path.join(app.template_folder,'dashboard_admin_main.html')):
            template = 'dashboard_admin_main.html'

        return render_template(template,
                               branches_dashboard=branches_dashboard,
                               total_stats=total_stats,
                               main_critical_list=main_critical_list,
                               main_expiring_list=main_expiring_list)

    elif current_user.role in [UserRole.SUBE_DEPO, UserRole.KLINIK]:
        user_wh_ids = [w.id for w in get_user_warehouses()]
        stats = { 'tp': 0, 'cs': 0, 'es': 0, 'ls': 0, 'ns': 0, 'os': 0, 'pr': 0, 'it': 0, 'total_cost': Decimal(0) }
        cs_list, es_list = [], []
        
        if user_wh_ids:
            stats['tp'] = db.session.query(func.count(distinct(Stock.product_id))).filter(Stock.warehouse_id.in_(user_wh_ids), Stock.quantity > 0).scalar() or 0
            branch_stocks = Stock.query.filter(Stock.warehouse_id.in_(user_wh_ids)).join(Product).filter(Product.is_active==True).options(db.joinedload(Stock.product), db.joinedload(Stock.warehouse)).all()
            thirty_days_later, today = date.today() + timedelta(days=30), date.today()
            
            # Maliyet Hesaplama için (DÜZELTME)
            # Subquery, her bir stok kalemi için en son alış fiyatını (adet bazında) bulur.
            subquery = select(StokGirisItem.birim_maliyet_adet_kdv_haric)\
                .join(StokGiris, StokGiris.id == StokGirisItem.stok_giris_id)\
                .where(StokGirisItem.product_id == Stock.product_id)\
                .order_by(desc(StokGiris.tarih))\
                .limit(1)\
                .as_scalar()
                
            total_cost_calculation = db.session.query(
                func.sum(Stock.quantity * subquery)
            ).filter(Stock.warehouse_id.in_(user_wh_ids), Stock.quantity > 0).scalar()
            
            try:
                stats['total_cost'] = Decimal(total_cost_calculation) if total_cost_calculation is not None else Decimal(0)
            except Exception:
                stats['total_cost'] = Decimal(0)


            for stock in branch_stocks:
                if not stock.product: continue
                is_critical = stock.product.critical_stock is not None and stock.quantity <= stock.product.critical_stock and stock.quantity > 0
                is_expiring = stock.expiry_date and today <= stock.expiry_date <= thirty_days_later and stock.quantity > 0
                if is_critical: 
                    stats['cs'] += 1; cs_list.append(stock)
                elif stock.quantity > 0 and stock.product.critical_stock and stock.product.critical_stock > 0 and stock.quantity <= stock.product.critical_stock * 2: 
                    stats['ls'] += 1
                elif stock.product.max_stock and stock.product.max_stock > 0 and stock.quantity > stock.product.max_stock: 
                    stats['os'] += 1
                elif stock.quantity > 0: 
                    stats['ns'] += 1
                if is_expiring:
                    stock.days_until_expiry = (stock.expiry_date - today).days
                    es_list.append(stock)
                    stats['es'] += 1
            stats['pr'] = Request.query.filter(Request.created_by == current_user.id, Request.status == Status.PENDING).count()
            stats['it'] = Request.query.filter(Request.to_warehouse_id.in_(user_wh_ids), Request.status == Status.IN_TRANSFER).count()

        template = 'dashboard.html'
        if os.path.exists(os.path.join(app.template_folder,'dashboard_branch.html')):
            template = 'dashboard_branch.html'

        template_stats = { 
            'total_products': stats['tp'], 
            'critical_stocks': stats['cs'], 
            'expiring_soon': stats['es'], 
            'low_stocks': stats['ls'], 
            'normal_stocks': stats['ns'], 
            'over_stocks': stats['os'], 
            'pending_requests': stats['pr'], 
            'incoming_transfers': stats['it'],
            'total_cost': stats['total_cost']
        }

        return render_template(template,
                               branch_stats=template_stats,
                               branch_critical_stocks=cs_list,
                               branch_expiring_soon=es_list)
    else:
        flash('Gösterge paneline erişim yetkiniz yok veya rolünüz tanımsız.', 'warning')
        return redirect(url_for('index'))

        
# --- Kullanıcı Yönetimi ---
@app.route('/users')
@login_required
def users():
    if not current_user.has_permission('can_view_users'):
        flash('Bu sayfaya erişim yetkiniz yok.', 'danger'); return redirect(url_for('dashboard'))

    users_list = User.query.order_by(User.username).all()
    branches = Branch.query.filter_by(is_active=True).order_by(Branch.name).all()
    return render_template('users.html', users=users_list, branches=branches)

@app.route('/users/add', methods=['POST'])
@login_required
def add_user():
    if not current_user.has_permission('can_add_users'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    username = request.form.get('username')
    email = request.form.get('email')
    password = request.form.get('password')
    role_key = request.form.get('role') 
    branch_id = request.form.get('branch_id')
    warehouse_id = request.form.get('warehouse_id') 

    if not all([username, email, password, role_key]):
        return jsonify({'success': False, 'message': 'Kullanıcı Adı, Email, Şifre ve Rol zorunludur'}), 400
    if User.query.filter(func.lower(User.username) == func.lower(username)).first():
        return jsonify({'success': False, 'message': 'Kullanıcı adı zaten mevcut'}), 400
    if User.query.filter(func.lower(User.email) == func.lower(email)).first():
        return jsonify({'success': False, 'message': 'E-posta adresi zaten mevcut'}), 400

    try:
        try:
            role_enum = UserRole[role_key] 
        except KeyError:
            return jsonify({'success': False, 'message': 'Geçersiz rol seçildi.'}), 400

        selected_branch_id = int(branch_id) if branch_id else None
        selected_warehouse_id = int(warehouse_id) if warehouse_id and role_enum == UserRole.KLINIK else None

        if role_enum in [UserRole.SUBE_DEPO, UserRole.KLINIK] and not selected_branch_id:
            return jsonify({'success': False, 'message': 'Şube Depo ve Klinik rolleri için şube seçimi zorunludur'}), 400
        
        # Klinik Kullanıcısı için Depo ataması zorunluluğu ve validasyon
        if role_enum == UserRole.KLINIK:
            if not selected_warehouse_id:
                return jsonify({'success': False, 'message': 'Klinik Kullanıcısı rolü için depo (klinik) seçimi zorunludur'}), 400
            wh = db.session.get(Warehouse, selected_warehouse_id)
            if not wh or wh.warehouse_type != WarehouseType.CLINIC or wh.branch_id != selected_branch_id:
                return jsonify({'success': False, 'message': 'Seçilen depo geçerli bir Klinik/Alt Depo değil veya şube ile eşleşmiyor.'}), 400
        
        final_branch_id = selected_branch_id if role_enum in [UserRole.SUBE_DEPO, UserRole.KLINIK] else None
        final_warehouse_id = selected_warehouse_id if role_enum == UserRole.KLINIK else None


        user = User(
            username=username,
            email=email,
            role=role_enum,
            branch_id=final_branch_id,
            warehouse_id=final_warehouse_id 
        )
        user.set_password(password)

        permission_fields = [attr for attr in dir(User) if attr.startswith('can_')]
        if role_enum == UserRole.ADMIN:
            for field in permission_fields:
                setattr(user, field, True)
        else:
            for field in permission_fields:
                has_perm = request.form.get(field) == 'true'
                setattr(user, field, has_perm)

        db.session.add(user)
        db.session.commit()

        log_activity(LogActionType.USER_CREATE, target_model='User', target_id=user.id, details={'username': user.username, 'role': user.role.value, 'branch_id': user.branch_id, 'warehouse_id': user.warehouse_id})
        return jsonify({'success': True, 'message': f"'{username}' kullanıcısı ({user.role.value}) başarıyla eklendi."})

    except ValueError:
        return jsonify({'success': False, 'message': 'Geçersiz Şube/Depo ID formatı.'}), 400
    except Exception as e:
        db.session.rollback()
        print(f"Add User Error: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası oluştu.'}), 500

@app.route('/users/edit', methods=['POST'])
@login_required
def edit_user():
    if not current_user.has_permission('can_edit_users'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    user_id = request.form.get('user_id')
    user = db.session.get(User, user_id)
    if not user:
        return jsonify({'success': False, 'message': 'Kullanıcı bulunamadı'}), 404

    username = request.form.get('username')
    email = request.form.get('email')
    password = request.form.get('password')
    role_key = request.form.get('role')
    branch_id = request.form.get('branch_id')
    warehouse_id = request.form.get('warehouse_id')
    is_active = request.form.get('is_active') == 'true'

    if not all([username, email, role_key]):
        return jsonify({'success': False, 'message': 'Kullanıcı adı, E-posta ve Rol zorunludur'}), 400
    if User.query.filter(func.lower(User.username) == func.lower(username), User.id != user_id).first():
        return jsonify({'success': False, 'message': 'Kullanıcı adı başkası tarafından kullanılıyor'}), 400
    if User.query.filter(func.lower(User.email) == func.lower(email), User.id != user_id).first():
        return jsonify({'success': False, 'message': 'E-posta adresi başkası tarafından kullanılıyor'}), 400

    try:
        old_data = {'username': user.username, 'email': user.email, 'role': user.role.value, 'branch_id': user.branch_id, 'is_active': user.is_active, 'warehouse_id': user.warehouse_id} 

        try:
            role_enum = UserRole[role_key]
        except KeyError:
            return jsonify({'success': False, 'message': 'Geçersiz rol seçildi.'}), 400

        selected_branch_id = int(branch_id) if branch_id else None
        selected_warehouse_id = int(warehouse_id) if warehouse_id and role_enum == UserRole.KLINIK else None

        if role_enum in [UserRole.SUBE_DEPO, UserRole.KLINIK] and not selected_branch_id:
            return jsonify({'success': False, 'message': 'Şube Depo ve Klinik rolleri için şube seçimi zorunludur'}), 400

        # Klinik Kullanıcısı için Depo ataması zorunluluğu ve validasyon
        if role_enum == UserRole.KLINIK:
            if not selected_warehouse_id:
                return jsonify({'success': False, 'message': 'Klinik Kullanıcısı rolü için depo (klinik) seçimi zorunludur'}), 400
            wh = db.session.get(Warehouse, selected_warehouse_id)
            if not wh or wh.warehouse_type != WarehouseType.CLINIC or wh.branch_id != selected_branch_id:
                return jsonify({'success': False, 'message': 'Seçilen depo geçerli bir Klinik/Alt Depo değil veya şube ile eşleşmiyor.'}), 400

        final_branch_id = selected_branch_id if role_enum in [UserRole.SUBE_DEPO, UserRole.KLINIK] else None
        final_warehouse_id = selected_warehouse_id if role_enum == UserRole.KLINIK else None
        
        user.username = username
        user.email = email
        user.role = role_enum
        user.branch_id = final_branch_id
        user.warehouse_id = final_warehouse_id 
        user.is_active = is_active

        if password:
            user.set_password(password)

        permission_fields = [attr for attr in dir(User) if attr.startswith('can_')]
        if role_enum != UserRole.ADMIN:
            for field in permission_fields:
                has_perm = request.form.get(field) == 'true'
                setattr(user, field, has_perm)
        else:
            for field in permission_fields:
                setattr(user, field, True)

        db.session.commit()
        new_data = {'username': user.username, 'email': user.email, 'role': user.role.value, 'branch_id': user.branch_id, 'is_active': user.is_active, 'warehouse_id': user.warehouse_id} 
        log_activity(LogActionType.USER_UPDATE, target_model='User', target_id=user.id, details={'old': old_data, 'new': new_data})
        return jsonify({'success': True, 'message': f"'{username}' kullanıcısı güncellendi."})

    except ValueError:
        return jsonify({'success': False, 'message': 'Geçersiz Şube/Depo ID formatı.'}), 400
    except Exception as e:
        db.session.rollback()
        print(f"Edit User Error: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası oluştu.'}), 500

@app.route('/users/delete', methods=['POST'])
@login_required
def delete_user():
    if not current_user.has_permission('can_delete_users'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    user_id = request.form.get('user_id')
    if user_id == str(current_user.id):
        return jsonify({'success': False, 'message': 'Kendinizi silemezsiniz!'}), 400

    user = db.session.get(User, user_id)
    if not user:
        return jsonify({'success': False, 'message': 'Kullanıcı bulunamadı'}), 404

    try:
        username = user.username
        # Kullanıcılar kalıcı silinmez, pasifleştirilir (daha güvenli)
        user.is_active = False
        db.session.commit()

        log_activity(LogActionType.USER_DEACTIVATE, target_model='User', target_id=user.id, details={'username': username})
        return jsonify({'success': True, 'message': f"'{username}' kullanıcısı pasif hale getirildi."})

    except Exception as e:
        db.session.rollback()
        print(f"User Deactivate Error: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': f'Veritabanı hatası oluştu.'}), 500

# --- Ürün Yönetimi ---
@app.route('/products')
@login_required
def products():
    if not current_user.has_permission('can_view_products'):
        flash('Bu sayfaya erişim yetkiniz yok.', 'danger'); return redirect(url_for('dashboard'))
    products_list = Product.query.filter_by(is_active=True).order_by(Product.name).all()
    return render_template('products.html', products=products_list)

@app.route('/products/add', methods=['POST'])
@login_required
def add_product():
    if not current_user.has_permission('can_add_products'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
        
    name = request.form.get('name')
    barcode_input = request.form.get('barcode', '').strip() or None
    unit = request.form.get('unit')
    critical_stock_str = request.form.get('critical_stock')
    max_stock_str = request.form.get('max_stock')
    description = request.form.get('description')

    if not all([name, unit, critical_stock_str, max_stock_str]):
        return jsonify({'success': False, 'message': 'Zorunlu alanlar eksik (Ad, Birim, Kritik, Max)'}), 400
        
    try:
        critical_stock = int(critical_stock_str)
        max_stock = int(max_stock_str)
        if critical_stock < 0 or max_stock < 0 or (max_stock > 0 and critical_stock >= max_stock):
            raise ValueError("Geçersiz stok değerleri")

        if not barcode_input:
            barcode_input = "869" + ''.join(random.choices(string.digits, k=10))
            while Product.query.filter_by(barcode=barcode_input).first():
                barcode_input = "869" + ''.join(random.choices(string.digits, k=10))
        elif Product.query.filter_by(barcode=barcode_input).first():
            return jsonify({'success': False, 'message': 'Bu barkod zaten kayıtlı'}), 400

        product = Product(name=name, barcode=barcode_input, unit=unit, critical_stock=critical_stock, max_stock=max_stock, description=description)
        db.session.add(product)
        db.session.flush()

        for warehouse in Warehouse.query.filter_by(warehouse_type=WarehouseType.CENTRAL_MAIN, is_active=True).all():
            if not Stock.query.filter_by(product_id=product.id, warehouse_id=warehouse.id).first():
                db.session.add(Stock(product_id=product.id, warehouse_id=warehouse.id, quantity=0))
        
        db.session.commit()
        log_activity(LogActionType.PRODUCT_CREATE, target_model='Product', target_id=product.id, details={'name': product.name, 'barcode': product.barcode})
        return jsonify({'success': True, 'message': f"'{name}' ürünü eklendi (Barkod: {barcode_input})", 'barcode': barcode_input})

    except ValueError as ve:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(ve)}), 400
    except Exception as e:
        db.session.rollback()
        print(f"Add Product Error: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası oluştu.'}), 500

@app.route('/products/edit', methods=['POST'])
@login_required
def edit_product():
    if not current_user.has_permission('can_edit_products'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
        
    product_id = request.form.get('product_id')
    product = db.session.get(Product, product_id)
    if not product:
        return jsonify({'success': False, 'message': 'Ürün bulunamadı'}), 404

    name = request.form.get('name')
    barcode = request.form.get('barcode', '').strip() or None
    unit = request.form.get('unit')
    critical_stock_str = request.form.get('critical_stock')
    max_stock_str = request.form.get('max_stock')
    description = request.form.get('description')
    is_active = request.form.get('is_active') == 'true'

    if not all([name, barcode, unit, critical_stock_str, max_stock_str]):
        return jsonify({'success': False, 'message': 'Zorunlu alanlar eksik'}), 400
    if Product.query.filter(Product.barcode == barcode, Product.id != product_id).first():
        return jsonify({'success': False, 'message': 'Bu barkod başka bir ürüne ait'}), 400

    try:
        old_data = {'name': product.name, 'barcode': product.barcode, 'unit': product.unit, 'critical': product.critical_stock, 'max': product.max_stock, 'active': product.is_active}
        
        critical_stock = int(critical_stock_str)
        max_stock = int(max_stock_str)
        if critical_stock < 0 or max_stock < 0 or (max_stock > 0 and critical_stock >= max_stock):
            raise ValueError("Geçersiz stok değerleri")

        product.name = name
        product.barcode = barcode
        product.unit = unit
        product.critical_stock = critical_stock
        product.max_stock = max_stock
        product.description = description
        product.is_active = is_active
        
        db.session.commit()
        
        new_data = {'name': product.name, 'barcode': product.barcode, 'unit': product.unit, 'critical': product.critical_stock, 'max': product.max_stock, 'active': product.is_active}
        log_activity(LogActionType.PRODUCT_UPDATE, target_model='Product', target_id=product.id, details={'old': old_data, 'new': new_data})
        return jsonify({'success': True, 'message': f"'{name}' ürünü güncellendi."})

    except ValueError as ve:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(ve)}), 400
    except Exception as e:
        db.session.rollback()
        print(f"Edit Product Error: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası oluştu.'}), 500

@app.route('/products/delete', methods=['POST'])
@login_required
def delete_product():
    if not current_user.has_permission('can_delete_products'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    product_id = request.form.get('product_id')
    product = db.session.get(Product, product_id)

    if not product:
        return jsonify({'success': False, 'message': 'Ürün bulunamadı'}), 404

    try:
        # Kalıcı silme (db.session.delete(product)) yerine pasifleştirme yap
        product_name = product.name
        product.is_active = False
        db.session.commit()

        # Log kaydını "Pasif Edildi" olarak güncelle
        log_activity(LogActionType.PRODUCT_DEACTIVATE, # Log tipini PRODUCT_DELETE yerine PRODUCT_DEACTIVATE olarak değiştir
                     target_model='Product',
                     target_id=product.id,
                     details={'name': product_name, 'action': 'deactivated'})

        # Mesajı "pasifleştirildi" olarak güncelle
        return jsonify({'success': True, 'message': f"'{product_name}' ürünü pasifleştirildi."})

    except Exception as e:
        db.session.rollback()
        print(f"Ürün Pasifleştirme Hatası: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası oluştu.'}), 500
        
# --- Talep Yönetimi ---
@app.route('/requests')
@login_required
def requests():
    if not current_user.has_permission('can_view_requests'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('dashboard'))
    query = Request.query.options(db.joinedload(Request.from_warehouse), db.joinedload(Request.to_warehouse), db.joinedload(Request.user))
    user_warehouse_ids = [w.id for w in get_user_warehouses()]
    if current_user.role != UserRole.ADMIN: query = query.filter(or_(Request.from_warehouse_id.in_(user_warehouse_ids), Request.to_warehouse_id.in_(user_warehouse_ids)))
    requests_list = query.order_by(Request.created_at.desc()).all()
    all_active_warehouses = Warehouse.query.filter_by(is_active=True).order_by(Warehouse.name).all()
    products_list = Product.query.filter_by(is_active=True).order_by(Product.name).all()
    user_warehouses_for_form = get_user_warehouses()
    # --- GÜNCELLEME --- Ana depoları warehouse_type'a göre filtrele
    main_warehouses_for_form = Warehouse.query.filter_by(warehouse_type=WarehouseType.CENTRAL_MAIN, is_active=True).all()
    return render_template('requests.html', requests=requests_list, warehouses=all_active_warehouses, products=products_list, user_warehouses=user_warehouses_for_form, main_warehouses=main_warehouses_for_form)

@app.route('/requests/add', methods=['POST'])
@login_required
def add_request():
    if not current_user.has_permission('can_add_requests'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    try:
        from_warehouse_id, to_warehouse_id, description, products, quantities = request.form.get('from_warehouse_id', type=int), request.form.get('to_warehouse_id', type=int), request.form.get('description', '').strip(), request.form.getlist('products[]', type=int), request.form.getlist('quantities[]', type=int)
        if not from_warehouse_id or not to_warehouse_id or from_warehouse_id == to_warehouse_id: raise ValueError('Geçersiz depo seçimi')
        if not can_access_warehouse(from_warehouse_id): return jsonify({'success': False, 'message': 'Kaynak depodan talep oluşturma yetkiniz yok'}), 403
        from_warehouse, to_warehouse = Warehouse.query.get(from_warehouse_id), Warehouse.query.get(to_warehouse_id)
        # --- GÜNCELLEME --- Şube/Ana depo kontrolleri warehouse_type'a göre güncellendi
        if current_user.role == UserRole.SUBE_DEPO and (
            from_warehouse.warehouse_type != WarehouseType.CENTRAL_MAIN or
            to_warehouse.branch_id != current_user.branch_id or
            to_warehouse.warehouse_type == WarehouseType.CENTRAL_MAIN):
                raise ValueError('Şube sadece Merkezi Ana Depodan kendi şubesindeki depoya/kliniğe talep yapabilir.')
        if current_user.role == UserRole.ANA_DEPO and from_warehouse.warehouse_type != WarehouseType.CENTRAL_MAIN:
            raise ValueError('Ana depo kullanıcısı sadece Merkezi Ana Depodan transfer başlatabilir.')
        valid_items = [{'product_id': p_id, 'quantity': q} for p_id, q in zip(products, quantities) if p_id and q > 0 and Product.query.get(p_id) and Product.query.get(p_id).is_active]
        if not valid_items: return jsonify({'success': False, 'message': 'Listeye geçerli ürün eklenmedi'}), 400
        request_obj = Request(request_no=generate_request_no(), from_warehouse_id=from_warehouse_id, to_warehouse_id=to_warehouse_id, description=description, created_by=current_user.id, status=Status.PENDING)
        db.session.add(request_obj); db.session.flush()
        for item_data in valid_items: db.session.add(RequestItem(request_id=request_obj.id, **item_data))
        db.session.commit()
        # --- LOGGING ADDED ---
        log_activity(LogActionType.REQUEST_CREATE, target_model='Request', target_id=request_obj.id, details={'request_no': request_obj.request_no, 'from': from_warehouse.name, 'to': to_warehouse.name, 'item_count': len(valid_items)})
        flash(f'{request_obj.request_no} numaralı talep başarıyla oluşturuldu.', 'success')
        return jsonify({'success': True, 'message': 'Talep başarıyla oluşturuldu'})
    except ValueError as ve: return jsonify({'success': False, 'message': str(ve)}), 400
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': f'Talep oluşturma hatası: {str(e)}'}), 500

@app.route('/requests/approve/<int:request_id>', methods=['POST'])
@login_required
def approve_request(request_id):
    if not current_user.has_permission('can_approve_requests'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    request_obj = Request.query.get_or_404(request_id)
    if not can_access_warehouse(request_obj.from_warehouse_id): return jsonify({'success': False, 'message': 'Kaynak depoya erişim yetkiniz yok'}), 403
    if request_obj.status != Status.PENDING: return jsonify({'success': False, 'message': 'Sadece bekleyen talepler onaylanabilir'}), 400
    try:
        for item in request_obj.items:
            total_stock = db.session.query(func.sum(Stock.quantity)).filter(Stock.product_id == item.product_id, Stock.warehouse_id == request_obj.from_warehouse_id).scalar() or 0
            if total_stock < item.quantity: return jsonify({'success': False, 'message': f"'{item.product.name}' için stok yetersiz (Mevcut: {total_stock})"})
        # DÜZELTME: updated_at'e UTC zamanı kaydedildi.
        request_obj.status, request_obj.updated_at = Status.APPROVED, datetime.utcnow()
        db.session.commit()
        # --- LOGGING ADDED ---
        log_activity(LogActionType.REQUEST_APPROVE, target_model='Request', target_id=request_obj.id, details={'request_no': request_obj.request_no})
        return jsonify({'success': True, 'message': 'Talep onaylandı.'})
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': f'Onaylama hatası: {str(e)}'}), 500

@app.route('/requests/reject/<int:request_id>', methods=['POST'])
@login_required
def reject_request(request_id):
    if not current_user.has_permission('can_approve_requests'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    request_obj = Request.query.get_or_404(request_id)
    if not can_access_warehouse(request_obj.from_warehouse_id): return jsonify({'success': False, 'message': 'Kaynak depoya erişim yetkiniz yok'}), 403
    if request_obj.status != Status.PENDING: return jsonify({'success': False, 'message': 'Sadece bekleyen talepler reddedilebilir'}), 400
    try:
        # DÜZELTME: updated_at'e UTC zamanı kaydedildi.
        request_obj.status, request_obj.updated_at = Status.REJECTED, datetime.utcnow(); db.session.commit()
        # --- LOGGING ADDED ---
        log_activity(LogActionType.REQUEST_REJECT, target_model='Request', target_id=request_obj.id, details={'request_no': request_obj.request_no})
        return jsonify({'success': True, 'message': 'Talep reddedildi.'})
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': f'Reddetme hatası: {str(e)}'}), 500

@app.route('/requests/edit/<int:request_id>', methods=['POST'])
@login_required
def edit_request(request_id):
    request_obj = Request.query.get_or_404(request_id)
    can_edit = current_user.has_permission('can_edit_own_requests') and request_obj.created_by == current_user.id
    if not (can_edit or current_user.role == UserRole.ADMIN): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    if request_obj.status != Status.PENDING: return jsonify({'success': False, 'message': 'Sadece bekleyen talepler düzenlenebilir'}), 400
    try:
        description, products_str, quantities_str = request.form.get('description', ''), request.form.getlist('products[]'), request.form.getlist('quantities[]')
        old_items = [{'product_id': item.product_id, 'quantity': item.quantity} for item in request_obj.items] # Log için
        request_obj.items.delete()
        valid_items_count = 0
        new_items = [] # Log için
        for p_id_str, q_str in zip(products_str, quantities_str):
            try: p_id, q = int(p_id_str), int(q_str)
            except: continue
            if p_id and q > 0 and Product.query.get(p_id):
                db.session.add(RequestItem(request_id=request_id, product_id=p_id, quantity=q)); valid_items_count += 1
                new_items.append({'product_id': p_id, 'quantity': q}) # Log için
        if valid_items_count == 0: db.session.rollback(); return jsonify({'success': False, 'message': 'Listeye geçerli ürün eklenmedi.'}), 400
        # DÜZELTME: updated_at'e UTC zamanı kaydedildi.
        request_obj.description, request_obj.updated_at = description, datetime.utcnow()
        db.session.commit()
        # --- LOGGING ADDED ---
        log_activity(LogActionType.REQUEST_EDIT, target_model='Request', target_id=request_obj.id, details={'request_no': request_obj.request_no, 'old_desc': request_obj.description, 'new_desc': description, 'old_items': old_items, 'new_items': new_items})
        return jsonify({'success': True, 'message': 'Talep güncellendi.'})
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': f'Güncelleme hatası: {str(e)}'}), 500

@app.route('/requests/delete/<int:request_id>', methods=['POST'])
@login_required
def delete_request(request_id):
    request_obj = Request.query.get_or_404(request_id)
    can_delete = current_user.has_permission('can_delete_own_requests') and request_obj.created_by == current_user.id
    if not (can_delete or current_user.role == UserRole.ADMIN): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    if request_obj.status not in [Status.PENDING, Status.REJECTED]: return jsonify({'success': False, 'message': 'Sadece bekleyen veya reddedilmiş talepler silinebilir'}), 400
    try:
        request_no = request_obj.request_no # Log için
        db.session.delete(request_obj); db.session.commit()
        # --- LOGGING ADDED ---
        log_activity(LogActionType.REQUEST_DELETE, target_model='Request', target_id=request_id, details={'request_no': request_obj.request_no})
        return jsonify({'success': True, 'message': 'Talep silindi.'})
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': f'Silme hatası: {str(e)}'}), 500

# --- Transfer Yönetimi ---
@app.route('/transfers')
@login_required
def transfers():
    if not current_user.has_permission('can_view_transfers'): 
        flash('Yetkiniz yok.', 'danger')
        return redirect(url_for('dashboard'))
    
    # DÜZELTME: joinedload(Request.items) kaldırıldı
    query = Request.query.filter(
        Request.status.in_([Status.APPROVED, Status.IN_TRANSFER, Status.DELIVERED, Status.COMPLETED])
    ).options(
        db.joinedload(Request.from_warehouse), 
        db.joinedload(Request.to_warehouse)
        # db.joinedload(Request.items) KALDIRILDI - lazy loading kullanılacak
    )
    
    # Admin tüm transferleri görür
    if current_user.role != UserRole.ADMIN:
        user_warehouse_ids = [w.id for w in get_user_warehouses()]
        query = query.filter(or_(
            Request.from_warehouse_id.in_(user_warehouse_ids), 
            Request.to_warehouse_id.in_(user_warehouse_ids)
        ))
    
    transfers_list = query.order_by(Request.updated_at.desc()).all() 
    user_warehouses = get_user_warehouses()
    
    return render_template('transfers.html', 
                         transfers=transfers_list, 
                         user_warehouses=user_warehouses,
                         Status=Status)

@app.route('/requests/start-transfer/<int:request_id>', methods=['POST'])
@login_required
def start_transfer(request_id):
    if not current_user.has_permission('can_start_transfers'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    request_obj = Request.query.get_or_404(request_id)
    
    if request_obj.status != Status.APPROVED: return jsonify({'success': False, 'message': 'Sadece onaylanmış talepler transfer edilebilir'}), 400
    
    if not can_access_warehouse(request_obj.from_warehouse_id): return jsonify({'success': False, 'message': 'Kaynak depoya erişim yetkiniz yok'}), 403
    
    try:
        # Stok kontrolü (Transfer sırasında stokların olup olmadığını kontrol eder)
        for item in request_obj.items:
            total_stock = db.session.query(func.sum(Stock.quantity)).filter(Stock.product_id == item.product_id, Stock.warehouse_id == request_obj.from_warehouse_id).scalar() or 0
            if total_stock < item.quantity: return jsonify({'success': False, 'message': f"'{item.product.name}' için stok yetersiz (Mevcut: {total_stock})"})
            
        request_obj.status, request_obj.updated_at = Status.IN_TRANSFER, datetime.utcnow()
        db.session.commit()
        log_activity(LogActionType.TRANSFER_START, target_model='Request', target_id=request_obj.id, details={'request_no': request_obj.request_no})
        return jsonify({'success': True, 'message': 'Transfer başlatıldı.'})
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': f'Başlatma hatası: {str(e)}'}), 500


@app.route('/api/transfer/start_with_barcode', methods=['POST'])
def start_transfer_with_barcode():
    # Bu rota, önceki app.py dosyanızda test amaçlı/eski bir rota gibi duruyordu
    # Eğer bu kullanılıyorsa, onu api_transfer_start_with_barcode ile değiştirmek en doğrusu
    # Şimdilik, orijinalindeki gibi bırakıldı, ancak işlevsiz bir mock rota olabilir.
    try:
        data = request.get_json()
        print("Gelen JSON verisi:", data)
        
        # Eğer JSON verisi yoksa
        if data is None:
            return jsonify({
                'success': False, 
                'error': 'Geçersiz JSON formatı',
                'received_data': str(request.data)
            }), 400
        
        request_no = data.get('requestNo')
        request_id = data.get('requestId')
        
        print(f"requestNo: {request_no}, requestId: {request_id}")
        
        # Validasyon
        if not request_no:
            return jsonify({
                'success': False, 
                'error': 'requestNo alanı gereklidir',
                'received_data': data
            }), 400
            
        if not request_id:
            return jsonify({
                'success': False, 
                'error': 'requestId alanı gereklidir',
                'received_data': data
            }), 400
        
        # Başarılı response
        return jsonify({
            'success': True,
            'message': 'Transfer başlatıldı',
            'data': {
                'requestNo': request_no,
                'requestId': request_id
            }
        })
        
    except Exception as e:
        print("Hata detayı:", str(e))
        return jsonify({
            'success': False, 
            'error': f'Sunucu hatası: {str(e)}'
        }), 500

@app.route('/requests/confirm-delivery/<int:request_id>', methods=['POST'])
@login_required
def confirm_delivery(request_id):
    if not current_user.has_permission('can_confirm_delivery'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    request_obj = Request.query.get_or_404(request_id)
    
    # Yetki kontrolü (Hedef depoya erişim)
    user_warehouses_ids = [w.id for w in get_user_warehouses()]
    if request_obj.to_warehouse_id not in user_warehouses_ids:
        return jsonify({'success': False, 'message': 'Bu transferi teslim alma yetkiniz yok'})
    
    if request_obj.status != Status.IN_TRANSFER: return jsonify({'success': False, 'message': 'Sadece yolda olan transferler teslim alınabilir'}), 400
    try:
        stock_changes = [] # Log için
        for item in request_obj.items:
            product_id, required_quantity = item.product_id, item.quantity
            source_stocks = Stock.query.filter(Stock.product_id == product_id, Stock.warehouse_id == request_obj.from_warehouse_id, Stock.quantity > 0).order_by(Stock.expiry_date.asc().nullsfirst()).all()
            if sum(s.quantity for s in source_stocks) < required_quantity: raise Exception(f"'{item.product.name}' için kaynak depoda stok kalmamış!")
            transferred = 0
            for src_stock in source_stocks:
                if transferred >= required_quantity: break
                amount = min(required_quantity - transferred, src_stock.quantity)
                if amount <= 0: continue
                tgt_stock = Stock.query.filter_by(product_id=product_id, warehouse_id=request_obj.to_warehouse_id, batch_number=src_stock.batch_number, expiry_date=src_stock.expiry_date).first()
                if tgt_stock: tgt_stock.quantity += amount; stock_changes.append({'type': 'update', 'id': tgt_stock.id, 'change': amount})
                else:
                    new_stock = Stock(product_id=product_id, warehouse_id=request_obj.to_warehouse_id, quantity=amount, batch_number=src_stock.batch_number, expiry_date=src_stock.expiry_date)
                    db.session.add(new_stock); db.session.flush(); stock_changes.append({'type': 'create', 'id': new_stock.id, 'change': amount})
                src_stock.quantity -= amount; stock_changes.append({'type': 'update', 'id': src_stock.id, 'change': -amount}); transferred += amount
            if transferred < required_quantity: raise Exception(f"'{item.product.name}' için stok transfer hatası.")
            
        request_obj.status, request_obj.updated_at = Status.DELIVERED, datetime.utcnow()
        db.session.commit()
        log_activity(LogActionType.TRANSFER_DELIVER, target_model='Request', target_id=request_obj.id, details={'request_no': request_obj.request_no, 'stock_changes': stock_changes})
        return jsonify({'success': True, 'message': 'Teslimat onaylandı, stoklar güncellendi.'})
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': f'Teslimat onaylama hatası: {str(e)}'}), 500

@app.route('/requests/complete-transfer/<int:request_id>', methods=['POST'])
@login_required
def complete_transfer(request_id):
    if not current_user.has_permission('can_complete_transfers'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    request_obj = Request.query.get_or_404(request_id)
    
    if not can_access_warehouse(request_obj.to_warehouse_id): return jsonify({'success': False, 'message': 'Hedef depoya erişim yetkiniz yok'}), 403
    
    if request_obj.status != Status.DELIVERED: return jsonify({'success': False, 'message': 'Sadece teslim edilmiş transferler tamamlanabilir'}), 400
    try:
        request_obj.status, request_obj.updated_at = Status.COMPLETED, datetime.utcnow(); db.session.commit()
        log_activity(LogActionType.TRANSFER_COMPLETE, target_model='Request', target_id=request_obj.id, details={'request_no': request_obj.request_no})
        return jsonify({'success': True, 'message': 'Transfer tamamlandı.'})
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': f'Tamamlama hatası: {str(e)}'}), 500

# app.py, complete_transfer rotasından sonra bu fonksiyonu ekleyin

@app.route('/requests/complete-transfer-by-barcode/<int:request_id>', methods=['POST'])
@login_required
def complete_transfer_by_barcode(request_id):
    # Yetki kontrolü (Transfer başlatma yetkisi olmalı)
    if not current_user.has_permission('can_start_transfers'): 
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
        
    request_obj = Request.query.get_or_404(request_id)
    
    # Sadece onaylanmış/bekleyen talepler barkodla toplanabilir
    if request_obj.status != Status.APPROVED and request_obj.status != Status.PENDING: 
        return jsonify({'success': False, 'message': 'Sadece onaylanmış/bekleyen talepler barkodla toplanabilir'}), 400
        
    if not can_access_warehouse(request_obj.from_warehouse_id): 
        return jsonify({'success': False, 'message': 'Kaynak depoda işlem yapma yetkiniz yok'}), 403
        
    try:
        data = request.get_json()
        scanned_items = data.get('items', [])
        
        if not scanned_items:
            return jsonify({'success': False, 'message': 'Taranmış ürün listesi boş.'}), 400

        stock_changes = []
        
        for scanned_item in scanned_items:
            # JavaScript'ten gelen format: { barcode: '123...', quantity: 5 }
            barcode = str(scanned_item.get('barcode')).strip()
            scanned_quantity = int(scanned_item.get('quantity'))
            
            if scanned_quantity <= 0: continue

            product = Product.query.filter_by(barcode=barcode, is_active=True).first()
            if not product:
                return jsonify({'success': False, 'message': f"Barkod ({barcode}) bulunamadı veya pasif."}), 400
                
            # Talep edilen miktarı çek (Kontrol için)
            requested_item = RequestItem.query.filter_by(request_id=request_id, product_id=product.id).first()
            if not requested_item:
                 return jsonify({'success': False, 'message': f"Talep listesinde {product.name} ürünü yok."}), 400

            # 1. Stok Kontrolü: Kaynak depoda yeterli miktarda stok var mı?
            total_available_stock = db.session.query(func.sum(Stock.quantity)).filter(
                Stock.product_id == product.id, 
                Stock.warehouse_id == request_obj.from_warehouse_id
            ).scalar() or 0
            
            if total_available_stock < scanned_quantity:
                return jsonify({'success': False, 'message': f"{product.name} ürünü için stok yetersiz! (Mevcut: {total_available_stock} | Toplanan: {scanned_quantity})"}), 400
            
            # 2. Stoktan Düşme (FIFO/SKT'ye göre)
            required_quantity = scanned_quantity
            source_stocks = Stock.query.filter(
                Stock.product_id == product.id, 
                Stock.warehouse_id == request_obj.from_warehouse_id, 
                Stock.quantity > 0
            ).order_by(Stock.expiry_date.asc().nullsfirst()).all()
            
            transferred_from_source = 0
            for src_stock in source_stocks:
                if transferred_from_source >= required_quantity: break
                
                amount = min(required_quantity - transferred_from_source, src_stock.quantity)
                if amount <= 0: continue
                
                # Stoktan Düş
                src_stock.quantity -= amount
                src_stock.updated_at = datetime.utcnow()
                stock_changes.append({'product_id': product.id, 'batch': src_stock.batch_number, 'change': -amount, 'source_stock_id': src_stock.id})
                transferred_from_source += amount
            
            if transferred_from_source != scanned_quantity:
                raise Exception(f"{product.name} için stok düşüm hatası. Transfer Edilen: {transferred_from_source} / Beklenen: {scanned_quantity}")
            
        
        # Talep durumunu güncelle
        request_obj.status = Status.IN_TRANSFER
        request_obj.updated_at = datetime.utcnow()
        db.session.commit()
        
        log_activity(
            LogActionType.TRANSFER_START_BARCODE, 
            target_model='Request', 
            target_id=request_obj.id, 
            details={'request_no': request_obj.request_no, 'scanned_items': scanned_items, 'stock_changes': stock_changes}
        )
        
        return jsonify({'success': True, 'message': 'Transfer başlatıldı ve ürünler kaynak stoktan düşüldü.'})
        
    except ValueError as ve: 
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Veri hatası: {str(ve)}'}), 400
    except Exception as e: 
        db.session.rollback()
        print(f"Barcode Transfer Error: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': f'Transfer başlatma hatası: {str(e)}'}), 500

# --- Tüketim Yönetimi ---
@app.route('/consumptions')
@login_required
def consumptions():
    if not current_user.has_permission('can_view_consumptions'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('dashboard'))
    query = Consumption.query.options(db.joinedload(Consumption.warehouse), db.joinedload(Consumption.user), db.joinedload(Consumption.cari))
    user_warehouse_ids = [w.id for w in get_user_warehouses()]
    if current_user.role != UserRole.ADMIN: query = query.filter(Consumption.warehouse_id.in_(user_warehouse_ids))
    consumptions_list = query.order_by(Consumption.created_at.desc()).all()
    warehouses_for_form = get_user_warehouses()
    all_cariler = CariKart.query.filter_by(is_active=True).order_by(CariKart.ad_soyad).all()
    return render_template('consumptions.html', consumptions=consumptions_list, warehouses=warehouses_for_form, cariler=all_cariler)

@app.route('/add_consumption', methods=['POST'])
@login_required
def add_consumption():
    if not current_user.has_permission('can_add_consumptions'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    try:
        warehouse_id_str = request.form.get('warehouse_id')
        cari_id_str = request.form.get('cari_id')
        description = request.form.get('description', '').strip()
        items_json_str = request.form.get('items_json')
        if not warehouse_id_str or not cari_id_str or not items_json_str:
            return jsonify({'success': False, 'message': 'Depo, Cari Kart ve Ürün Listesi zorunludur'}), 400
        warehouse_id = int(warehouse_id_str); cari_id = int(cari_id_str)
        if not can_access_warehouse(warehouse_id):
            return jsonify({'success': False, 'message': 'Seçilen depodan tüketim yapma yetkiniz yok'}), 403
        try: items_from_json = json.loads(items_json_str)
        except json.JSONDecodeError: return jsonify({'success': False, 'message': 'Ürün listesi formatı bozuk.'}), 400
        if not items_from_json: return jsonify({'success': False, 'message': 'Listeye geçerli ürün eklenmedi'}), 400
        items_to_consume = [{'product_id': int(item_data['id']), 'quantity': int(item_data['quantity'])} for item_data in items_from_json if item_data.get('id') and item_data.get('quantity') and int(item_data['quantity']) > 0]
        if not items_to_consume: return jsonify({'success': False, 'message': 'Listede geçerli ürün bulunamadı'}), 400

        consumption_no = generate_consumption_no()
        # DÜZELTME: created_at UTC olarak kaydedildi.
        consumption = Consumption(consumption_no=consumption_no, warehouse_id=warehouse_id, cari_id=cari_id, description=description, created_by=current_user.id, created_at=datetime.utcnow())
        db.session.add(consumption); db.session.flush()
        consumed_items_details = [] # Log için

        for item_data in items_to_consume:
            product_id, quantity_to_consume = item_data['product_id'], item_data['quantity']
            stocks = Stock.query.filter(Stock.product_id == product_id, Stock.warehouse_id == warehouse_id, Stock.quantity > 0).order_by(Stock.expiry_date.asc().nullsfirst()).all()
            total_available = sum(s.quantity for s in stocks)
            if total_available < quantity_to_consume:
                db.session.rollback(); return jsonify({'success': False, 'message': f"'{Product.query.get(product_id).name}' için stok yetersiz (Mevcut: {total_available})"})
            consumed = 0
            for stock in stocks:
                if consumed >= quantity_to_consume: break
                consume_amount = min(quantity_to_consume - consumed, stock.quantity)
                if consume_amount <= 0: continue
                # Tüketim kalemini kaydet
                consumption_item = ConsumptionItem(consumption_id=consumption.id, product_id=product_id, quantity=consume_amount, batch_number=stock.batch_number, expiry_date=stock.expiry_date)
                db.session.add(consumption_item)
                consumed_items_details.append({'product_id': product_id, 'qty': consume_amount, 'batch': stock.batch_number, 'expiry': stock.expiry_date}) # Log için
                stock.quantity -= consume_amount; consumed += consume_amount
            if consumed < quantity_to_consume:
                db.session.rollback(); raise Exception(f"Stok düşürmede hata: {Product.query.get(product_id).name}")

        db.session.commit()
        # --- LOGGING ADDED ---
        log_activity(LogActionType.CONSUMPTION_CREATE, target_model='Consumption', target_id=consumption.id, details={'consumption_no': consumption.consumption_no, 'warehouse_id': warehouse_id, 'cari_id': cari_id, 'items': consumed_items_details})
        flash(f'{consumption_no} numaralı tüketim fişi oluşturuldu.', 'success')
        return jsonify({'success': True, 'message': 'Tüketim fişi oluşturuldu', 'consumption_no': consumption_no})
    except ValueError as ve: db.session.rollback(); return jsonify({'success': False, 'message': f'Geçersiz sayısal değer: {str(ve)}'}), 400
    except Exception as e:
        db.session.rollback(); traceback.print_exc(); return jsonify({'success': False, 'message': f'Hata: {str(e)}'}), 500

@app.route('/delete_consumption', methods=['POST'])
@login_required
def delete_consumption():
    if not current_user.has_permission('can_delete_consumptions'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    consumption_id = request.form.get('consumption_id')
    consumption = Consumption.query.get(consumption_id)
    if not consumption: return jsonify({'success': False, 'message': 'Tüketim fişi bulunamadı'}), 404
    if not can_access_warehouse(consumption.warehouse_id): return jsonify({'success': False, 'message': 'Bu fişi iptal etme yetkiniz yok'}), 403
    try:
        consumption_no = consumption.consumption_no # Log için
        warehouse_id = consumption.warehouse_id     # Log için
        returned_items = [] # Log için
        for item in consumption.items:
            stock = Stock.query.filter_by(product_id=item.product_id, warehouse_id=consumption.warehouse_id, batch_number=item.batch_number, expiry_date=item.expiry_date).first() # SKT de eklendi
            if stock: stock.quantity += item.quantity
            else: db.session.add(Stock(product_id=item.product_id, warehouse_id=consumption.warehouse_id, quantity=item.quantity, batch_number=item.batch_number, expiry_date=item.expiry_date))
            returned_items.append({'product_id': item.product_id, 'qty': item.quantity, 'batch': item.batch_number, 'expiry': item.expiry_date}) # Log için
        db.session.delete(consumption)
        db.session.commit()
        # --- LOGGING ADDED ---
        log_activity(LogActionType.CONSUMPTION_DELETE, target_model='Consumption', target_id=consumption_id, details={'consumption_no': consumption_no, 'warehouse_id': warehouse_id, 'returned_items': returned_items})
        return jsonify({'success': True, 'message': 'Tüketim fişi iptal edildi ve stoklar geri eklendi.'})
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': f'İptal hatası: {str(e)}'}), 500


# --- Stok Yönetimi ---
@app.route('/stocks')
@login_required
def stocks():
    if not current_user.has_permission('can_view_stocks'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('dashboard'))
    query = Stock.query.join(Product).filter(Product.is_active == True).join(Warehouse).filter(Warehouse.is_active == True).options(db.joinedload(Stock.product), db.joinedload(Stock.warehouse))
    user_warehouses = get_user_warehouses()
    if current_user.role != UserRole.ADMIN: query = query.filter(Stock.warehouse_id.in_([w.id for w in user_warehouses]))
    stocks_list = query.order_by(Warehouse.name, Product.name, Stock.expiry_date.asc().nullsfirst()).all()
    # Filtreleme için tüm aktif depolar (admin değilse user_warehouses kullanılır)
    warehouses_for_filter = Warehouse.query.filter_by(is_active=True).order_by(Warehouse.name).all() if current_user.role == UserRole.ADMIN else user_warehouses
    return render_template('stocks.html', stocks=stocks_list, warehouses=warehouses_for_filter)

@app.route('/stocks/adjust', methods=['POST'], endpoint='update_stock')
@login_required
def adjust_stock():
    if not current_user.has_permission('can_adjust_stocks'): 
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    try:
        stock_id = request.form.get('stock_id')
        adjustment_type = request.form.get('adjustment_type', 'set')
        quantity_str = request.form.get('quantity')
        batch_number = request.form.get('batch_number', '').strip() or None # Boş stringi None yap
        expiry_date_str = request.form.get('expiry_date') or None
        reason = request.form.get('reason', 'Stok Düzeltmesi')

        if not stock_id or quantity_str is None or not adjustment_type:
            return jsonify({'success': False, 'message': 'Gerekli alanlar eksik (stock_id, quantity, adjustment_type).'}), 400

        stock = Stock.query.get(stock_id)
        if not stock: 
            return jsonify({'success': False, 'message': 'Stok kaydı bulunamadı'}), 404
        if not can_access_warehouse(stock.warehouse_id): 
            return jsonify({'success': False, 'message': 'Bu depo üzerinde yetkiniz yok'}), 403

        old_quantity = stock.quantity
        old_batch = stock.batch_number
        old_expiry = stock.expiry_date
        
        quantity = int(quantity_str)
        expiry_date = datetime.strptime(expiry_date_str, '%Y-%m-%d').date() if expiry_date_str and expiry_date_str.strip() else None
        action_desc = ""

        if adjustment_type == 'set':
            if quantity < 0: 
                raise ValueError("Miktar negatif olamaz")

            # --- YENİ KONTROL BAŞLANGICI ---
            # Girilen yeni parti/SKT kombinasyonuyla başka bir kayıt var mı?
            existing_target_stock = Stock.query.filter(
                Stock.product_id == stock.product_id,
                Stock.warehouse_id == stock.warehouse_id,
                Stock.batch_number == batch_number,
                Stock.expiry_date == expiry_date,
                Stock.id != stock.id # Kendisi hariç
            ).first()

            if existing_target_stock:
                # VARSA: Miktarları birleştir ve mevcut kaydı sıfırla
                existing_target_stock.quantity += quantity
                stock.quantity = 0 # Eski kayıt sıfırlandı
                action_desc = f"Kayıt birleştirildi. {batch_number or '-'} partisine {quantity} eklendi (Yeni Toplam: {existing_target_stock.quantity}). Eski kayıt sıfırlandı."
                
                # İsteğe bağlı: Sıfırlanan eski kaydı silebiliriz
                # db.session.delete(stock) 
                # action_desc = f"Kayıt birleştirildi... Eski kayıt silindi."

            else:
                # YOKSA: Normal şekilde güncelle
                stock.quantity = quantity
                stock.batch_number = batch_number
                stock.expiry_date = expiry_date
                action_desc = f"miktar {quantity}, parti {batch_number or '-'}, SKT {expiry_date_str or '-'} olarak ayarlandı"
            # --- YENİ KONTROL SONU ---

        elif adjustment_type == 'add':
            if quantity <= 0: 
                raise ValueError("Eklenecek miktar pozitif olmalı")
            stock.quantity += quantity
            action_desc = f"{quantity} adet eklendi (Yeni Miktar: {stock.quantity})"
        
        elif adjustment_type == 'remove':
            if quantity <= 0: 
                raise ValueError("Çıkarılacak miktar pozitif olmalı")
            if stock.quantity < quantity: 
                return jsonify({'success': False, 'message': f'Çıkarılacak miktar ({quantity}) mevcut stoktan ({stock.quantity}) fazla'}), 400 # 400 eklendi
            stock.quantity -= quantity
            action_desc = f"{quantity} adet çıkarıldı (Kalan Miktar: {stock.quantity})"
        
        else:
            return jsonify({'success': False, 'message': 'Geçersiz işlem türü'}), 400

        stock.updated_at = datetime.utcnow()
        db.session.commit()
        
        log_activity(
            LogActionType.STOCK_ADJUST, target_model='Stock', target_id=stock.id,
            details={
                'product_id': stock.product_id, 'warehouse_id': stock.warehouse_id,
                'old': {'qty': old_quantity, 'batch': old_batch, 'expiry': old_expiry},
                'new': {'qty': stock.quantity, 'batch': stock.batch_number, 'expiry': stock.expiry_date},
                'type': adjustment_type, 'amount': quantity if adjustment_type != 'set' else None, 'reason': reason
            }
        )
        return jsonify({'success': True, 'message': f'Stok güncellendi: {action_desc}'})

    except ValueError as ve:
        print(f"ValueError: {ve}")
        return jsonify({'success': False, 'message': str(ve)}), 400
    except Exception as e:
        db.session.rollback()
        print(f"Adjust Stock Error: {e}")
        traceback.print_exc()
        # Veritabanı bütünlük hatasını yakala (fallback)
        if "UNIQUE constraint failed" in str(e) or "IntegrityError" in str(e):
            return jsonify({'success': False, 'message': 'Hata: Bu parti/SKT kombinasyonu zaten mevcut.'}), 500
        return jsonify({'success': False, 'message': f'Stok düzeltme hatası: {str(e)}'}), 500
        
@app.route('/stocks/delete', methods=['POST'])
@login_required
def delete_stock():
    if not current_user.has_permission('can_delete_zero_stocks'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    stock_id = request.form.get('stock_id'); stock = Stock.query.get(stock_id)
    if not stock or not can_access_warehouse(stock.warehouse_id): return jsonify({'success': False, 'message': 'Stok kaydı bulunamadı veya yetkiniz yok'}), 403
    try:
        if stock.quantity > 0: return jsonify({'success': False, 'message': 'Sadece miktarı 0 olan stok kayıtları silinebilir.'}), 400
        stock_details = {'product_id': stock.product_id, 'warehouse_id': stock.warehouse_id, 'batch': stock.batch_number, 'expiry': stock.expiry_date.strftime('%Y-%m-%d') if stock.expiry_date else None}
        db.session.delete(stock); db.session.commit()
        # --- LOGGING ADDED ---
        log_activity(LogActionType.STOCK_DELETE_ZERO, target_model='Stock', target_id=stock_id, details=stock_details)
        return jsonify({'success': True, 'message': 'Stok kaydı (parti/SKT detayı) silindi.'})
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': f'Silme hatası: {str(e)}'}), 500


# --- Stok Aktarma (Excel/CSV) Rotaları ---
@app.route('/stocks/import')
@login_required
def import_stocks():
    if not current_user.has_permission('can_import_stocks') or not IMPORT_AVAILABLE:
        flash('Yetkiniz yok veya gerekli kütüphaneler (pandas, openpyxl) kurulu değil.', 'danger')
        return redirect(url_for('stocks'))
    warehouses = get_user_warehouses()
    return render_template('import_stocks.html', warehouses=warehouses, import_available=IMPORT_AVAILABLE)

@app.route('/stocks/import/template')
@login_required
def download_import_template():
    # ... (Fonksiyon aynı) ...
    if not current_user.has_permission('can_import_stocks') or not IMPORT_AVAILABLE: return redirect(url_for('import_stocks'))
    try:
        sample = {'barkod': ['869...', '869...'], 'depo_id': [1, 1], 'miktar': [100, 50], 'parti_no': ['LOT001', 'LOT002'], 'skt': ['2025-12-31', '2026-06-30']}
        df = pd.DataFrame(sample); output = io.BytesIO()
        try: engine = 'xlsxwriter' ; import xlsxwriter
        except ImportError: engine = 'openpyxl'
        with pd.ExcelWriter(output, engine=engine) as writer:
            df.to_excel(writer, sheet_name='Stok_Sablonu', index=False)
            if engine == 'xlsxwriter':
                worksheet = writer.sheets['Stok_Sablonu']
                worksheet.set_column('A:A', 15); worksheet.set_column('B:B', 10); worksheet.set_column('C:C', 10)
                worksheet.set_column('D:D', 12); worksheet.set_column('E:E', 12)
        output.seek(0)
        return send_file(output, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', as_attachment=True, download_name='stok_import_sablonu.xlsx')
    except Exception as e: flash(f'Şablon oluşturma hatası: {str(e)}', 'danger'); return redirect(url_for('import_stocks'))

@app.route('/stocks/import/upload', methods=['POST'])
@login_required
def import_stocks_upload():
    if not current_user.has_permission('can_import_stocks') or not IMPORT_AVAILABLE: return jsonify({'success': False, 'message': 'Yetkiniz yok veya kütüphaneler kurulu değil.'}), 403
    try:
        if 'file' not in request.files or request.files['file'].filename == '': return jsonify({'success': False, 'message': 'Dosya seçilmedi.'}), 400
        file = request.files['file']
        if not (file.filename.endswith(('.xlsx', '.xls', '.csv'))): return jsonify({'success': False, 'message': 'Geçersiz dosya formatı.'}), 400

        def process_stock_import(file_stream):
            # ... (Dosya okuma ve satır işleme mantığı aynı) ...
            results = {'total': 0, 'success': 0, 'errors': 0, 'error_details': [], 'added': 0, 'updated': 0}
            
            try:
                if file.filename.endswith('.csv'):
                    df = pd.read_csv(file_stream)
                else:
                    df = pd.read_excel(file_stream, engine='openpyxl') # engine='openpyxl' eklendi
                
                df.columns = [c.lower().strip() for c in df.columns]
                required_cols = {'barkod', 'depo_id', 'miktar'}
                if not required_cols.issubset(df.columns):
                    return {'success': False, 'message': f"Eksik sütunlar. Gerekli: {required_cols}", 'results': results}

                results['total'] = len(df)
                
                for index, row in df.iterrows():
                    try:
                        barcode = str(row['barkod']).strip()
                        warehouse_id = int(row['depo_id'])
                        quantity = int(row['miktar'])
                        batch_number = str(row.get('parti_no', '')).strip() or None
                        expiry_date_str = str(row.get('skt', '')).strip() or None
                        
                        product = Product.query.filter_by(barcode=barcode, is_active=True).first()
                        if not product:
                            raise ValueError(f"Barkod bulunamadı/pasif: {barcode}")
                        
                        if not can_access_warehouse(warehouse_id):
                            raise ValueError(f"Depo ID {warehouse_id} için yetki yok.")
                        
                        expiry_date = None
                        if expiry_date_str and expiry_date_str.lower() not in ['nan', 'nat', '']:
                            try:
                                expiry_date = pd.to_datetime(expiry_date_str).date()
                            except:
                                raise ValueError(f"Geçersiz SKT formatı: {expiry_date_str}")

                        stock = Stock.query.filter_by(
                            product_id=product.id,
                            warehouse_id=warehouse_id,
                            batch_number=batch_number,
                            expiry_date=expiry_date
                        ).first()
                        
                        if stock:
                            stock.quantity = quantity # Varsa miktarını GÜNCELLE/AYARLA (ve ya += quantity de olabilir, karara bağlı)
                            # DÜZELTME: updated_at'e UTC zamanı kaydedildi.
                            stock.updated_at = datetime.utcnow()
                            results['updated'] += 1
                        else:
                            stock = Stock(
                                product_id=product.id,
                                warehouse_id=warehouse_id,
                                quantity=quantity,
                                batch_number=batch_number,
                                expiry_date=expiry_date
                            )
                            db.session.add(stock)
                            results['added'] += 1
                        
                        results['success'] += 1
                        
                    except Exception as e:
                        results['errors'] += 1
                        results['error_details'].append(f"Satır {index + 2}: {e}")
            except Exception as read_e:
                return {'success': False, 'message': f"Dosya okuma hatası: {read_e}", 'results': results}
            
            # ... (Dosya okuma ve satır işleme mantığı aynı) ...
            
            if results['errors'] == 0:
                db.session.commit(); msg = f'Import tamamlandı: {results["success"]}/{results["total"]} kayıt işlendi.'
                flash(msg, 'success')
            else:
                db.session.rollback(); msg = f'Import tamamlanamadı. {results["errors"]} satırda hata. Logları kontrol edin.'
                flash(msg, 'danger'); print("--- Stok Aktarma Hataları ---"); [print(err) for err in results['error_details']]; print("----------------------------")
            return {'success': results['errors'] == 0, 'message': msg, 'results': results}

        result = process_stock_import(file.stream)
        # --- LOGGING ADDED ---
        if result['success']:
            log_activity(LogActionType.STOCK_IMPORT, details={'filename': secure_filename(file.filename), 'total': result['results']['total'], 'added': result['results']['added'], 'updated': result['results']['updated']})
        return jsonify(result)
    except Exception as e:
        db.session.rollback(); print(f"File processing error: {e}"); traceback.print_exc(); return jsonify({'success': False, 'message': f'Dosya işleme hatası: {str(e)}'}), 500


# --- Depo & Şube Yönetimi ---
@app.route('/warehouses')
@login_required
def warehouses():
    if not current_user.has_permission('can_manage_warehouses'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('dashboard'))
    branches = Branch.query.order_by(Branch.name).all()
    warehouses_list = Warehouse.query.order_by(Warehouse.name).all()
    # --- GÜNCELLEME --- WarehouseType Enum'ını template'e gönder
    return render_template('warehouses.html', branches=branches, warehouses=warehouses_list, warehouse_types=WarehouseType)

@app.route('/branches/add', methods=['POST'])
@login_required
def add_branch():
    if not current_user.has_permission('can_manage_warehouses'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    name, code, address, phone = request.form.get('name'), request.form.get('code', '').strip().upper(), request.form.get('address'), request.form.get('phone')
    if not name or not code: return jsonify({'success': False, 'message': 'Şube Adı ve Kodu zorunludur'}), 400
    if Branch.query.filter_by(code=code).first(): return jsonify({'success': False, 'message': 'Bu kod zaten kullanılıyor'}), 400
    try:
        branch = Branch(name=name, code=code, address=address, phone=phone)
        db.session.add(branch); db.session.commit()
        # --- LOGGING ADDED ---
        log_activity(LogActionType.BRANCH_CREATE, target_model='Branch', target_id=branch.id, details={'name': name, 'code': code})
        return jsonify({'success': True, 'message': f"'{name}' şubesi eklendi."})
    except Exception as e: db.session.rollback(); return jsonify({'success': False, 'message': 'Veritabanı hatası.'}), 500

@app.route('/warehouses/add', methods=['POST'])
@login_required
def add_warehouse():
    if not current_user.has_permission('can_manage_warehouses'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    name = request.form.get('name')
    code = request.form.get('code', '').strip().upper()
    branch_id_str = request.form.get('branch_id')
    warehouse_type_str = request.form.get('warehouse_type') # Bu 'CLINIC', 'BRANCH_MAIN' gibi gelmeli

    # --- YENİ: Gelen verileri loglama (hata ayıklama için) ---
    print(f"--- add_warehouse Gelen Veri ---")
    print(f"Name: {name}")
    print(f"Code: {code}")
    print(f"Branch ID Str: {branch_id_str}")
    print(f"Warehouse Type Str: {warehouse_type_str}")
    print(f"--------------------------------")

    # Temel validasyonlar
    if not all([name, code, branch_id_str, warehouse_type_str]):
        return jsonify({'success': False, 'message': 'Zorunlu alanlar eksik (Ad, Kod, Şube, Tip)'}), 400
    if Warehouse.query.filter_by(code=code).first():
        return jsonify({'success': False, 'message': 'Bu depo kodu zaten kullanılıyor'}), 400

    branch_id = None
    warehouse_type = None

    # Şube ID'sini integer'a çevirme ve kontrol
    try:
        branch_id = int(branch_id_str)
        # --- GÜNCELLEME: session.get kullanıldı ---
        # if not Branch.query.get(branch_id):
        if not db.session.get(Branch, branch_id):
            print(f"HATA: Branch ID {branch_id} bulunamadı.") # Log
            return jsonify({'success': False, 'message': 'Geçersiz şube seçildi.'}), 400
    except (ValueError, TypeError):
        print(f"HATA: Branch ID '{branch_id_str}' integer'a çevrilemedi.") # Log
        return jsonify({'success': False, 'message': 'Geçersiz Şube ID formatı.'}), 400

    # Depo Tipini Enum'a çevirme
    try:
        warehouse_type = WarehouseType[warehouse_type_str] # Enum key'ine göre bul (örn: WarehouseType['CLINIC'])
    except KeyError:
        print(f"HATA: Warehouse Type '{warehouse_type_str}' geçerli bir enum key değil.") # Log
        # Belki value'ya göre de deneyebiliriz (güvenlik için çok önerilmez ama fallback olabilir)
        try:
            warehouse_type = WarehouseType(warehouse_type_str) # Enum value'suna göre bul (örn: WarehouseType('Klinik / Alt Depo'))
        except ValueError:
            print(f"HATA: Warehouse Type '{warehouse_type_str}' value olarak da bulunamadı.") # Log
            return jsonify({'success': False, 'message': 'Geçersiz Depo Tipi seçildi.'}), 400
    except Exception as e:
        print(f"HATA: Warehouse Type enum çevirme hatası: {e}") # Log
        return jsonify({'success': False, 'message': f'Depo tipi işlenirken hata: {e}'}), 400

    # Veritabanı işlemi
    try:
        warehouse = Warehouse(
            name=name,
            code=code,
            branch_id=branch_id,
            warehouse_type=warehouse_type # Enum nesnesi olarak ata
        )
        db.session.add(warehouse)
        db.session.flush() # ID'yi almak için
        db.session.commit()

        # Loglama
        log_activity(LogActionType.WAREHOUSE_CREATE, target_model='Warehouse', target_id=warehouse.id, details={'name': name, 'code': code, 'type': warehouse_type.value, 'branch_id': branch_id})

        message = f"'{name}' deposu ({warehouse_type.value}) başarıyla eklendi."

        # Ana depolara sıfır stok ekleme mantığı (Sadece CENTRAL_MAIN için)
        if warehouse.is_main: # is_main property'si CENTRAL_MAIN kontrolü yapar
            products = Product.query.filter_by(is_active=True).all()
            added_count = 0
            existing_stock_product_ids = {s.product_id for s in Stock.query.filter_by(warehouse_id=warehouse.id).all()}
            for p in products:
                if p.id not in existing_stock_product_ids:
                    db.session.add(Stock(product_id=p.id, warehouse_id=warehouse.id, quantity=0))
                    added_count += 1
            if added_count > 0:
                db.session.commit()
                message += f" {added_count} ürün için 0 stok kaydı oluşturuldu."

        return jsonify({'success': True, 'message': message})

    except Exception as e:
        db.session.rollback()
        print(f"Veritabanı Hatası (add_warehouse): {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': f'Veritabanı hatası: {e}'}), 500
        
@app.route('/branches/edit', methods=['POST'])
@login_required
def edit_branch():
    if not current_user.has_permission('can_manage_warehouses'): # Yetki kontrolü (can_manage_warehouses?) - Admin olmalı
        if current_user.role != UserRole.ADMIN: # Ekstra kontrol
            return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    branch_id = request.form.get('branch_id')
    branch = db.session.get(Branch, branch_id) # session.get kullanıldı
    if not branch:
        return jsonify({'success': False, 'message': 'Şube bulunamadı'}), 404

    name = request.form.get('name')
    code = request.form.get('code', '').strip().upper()
    address = request.form.get('address')
    phone = request.form.get('phone')
    # JS'den 'true'/'false' string geliyor, Python bool'a çevir
    is_active = request.form.get('is_active') == 'true'

    # --- Detaylı Loglama (Hata Ayıklama) ---
    print(f"--- edit_branch Gelen Veri ---")
    print(f"Branch ID: {branch_id}")
    print(f"Name: {name}")
    print(f"Code: {code}")
    print(f"Address: {address}")
    print(f"Phone: {phone}")
    print(f"Is Active: {is_active} (Gelen: '{request.form.get('is_active')}')") # Gelen ham veriyi de yazdır
    print(f"-----------------------------")

    # Validasyonlar
    if not name or not code:
        return jsonify({'success': False, 'message': 'Şube Adı ve Kodu zorunludur'}), 400
    # Başka bir şube bu kodu kullanıyor mu?
    existing_branch_with_code = Branch.query.filter(Branch.code == code, Branch.id != branch_id).first()
    if existing_branch_with_code:
        print(f"HATA: Kod '{code}' zaten Şube ID {existing_branch_with_code.id} tarafından kullanılıyor.")
        return jsonify({'success': False, 'message': f"Bu kod ('{code}') zaten başka bir şubeye ait."}), 400
    # Başka bir şube bu adı kullanıyor mu? (Opsiyonel ama iyi bir kontrol olabilir)
    # existing_branch_with_name = Branch.query.filter(Branch.name == name, Branch.id != branch_id).first()
    # if existing_branch_with_name:
    #     print(f"HATA: İsim '{name}' zaten Şube ID {existing_branch_with_name.id} tarafından kullanılıyor.")
    #     return jsonify({'success': False, 'message': f"Bu isim ('{name}') zaten başka bir şubeye ait."}), 400

    try:
        old_data = {'name': branch.name, 'code': branch.code, 'address': branch.address, 'phone': branch.phone, 'active': branch.is_active}

        branch.name = name
        branch.code = code
        branch.address = address
        branch.phone = phone
        branch.is_active = is_active # Python bool değeri atanıyor

        print(f"Kaydedilecek Branch Verisi: Name={branch.name}, Code={branch.code}, Active={branch.is_active}") # Commit öncesi kontrol

        db.session.commit()

        new_data = {'name': branch.name, 'code': branch.code, 'address': branch.address, 'phone': branch.phone, 'active': branch.is_active}
        log_activity(LogActionType.BRANCH_UPDATE, target_model='Branch', target_id=branch.id, details={'old': old_data, 'new': new_data})
        return jsonify({'success': True, 'message': f"'{name}' şubesi güncellendi."})

    except Exception as e:
        db.session.rollback()
        print(f"!!! Veritabanı Hatası (edit_branch): {e}") # Detaylı hata terminale yazdırılır
        traceback.print_exc() # Hatanın tam izini yazdır
        # Kullanıcıya genel mesaj gösterilir
        return jsonify({'success': False, 'message': f'Veritabanı hatası oluştu. Detaylar için sistem loglarına bakın.'}), 500
@app.route('/warehouses/edit', methods=['POST'])
@login_required
def edit_warehouse():
    if not current_user.has_permission('can_manage_warehouses'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    warehouse_id = request.form.get('warehouse_id')
    # --- GÜNCELLEME: session.get kullanıldı ---
    # warehouse = Warehouse.query.get(warehouse_id)
    warehouse = db.session.get(Warehouse, warehouse_id)
    if not warehouse:
        return jsonify({'success': False, 'message': 'Depo bulunamadı'}), 404

    name = request.form.get('name')
    code = request.form.get('code', '').strip().upper()
    branch_id_str = request.form.get('branch_id')
    warehouse_type_str = request.form.get('warehouse_type') # JS 'CLINIC', 'BRANCH_MAIN' etc. göndermeli
    # --- GÜNCELLEME: Checkbox değeri doğru alınıyor ---
    is_active = request.form.get('is_active') == 'true' # JS 'true'/'false' string gönderiyor

    # --- YENİ: Gelen verileri loglama (hata ayıklama için) ---
    print(f"--- edit_warehouse Gelen Veri ---")
    print(f"Warehouse ID: {warehouse_id}")
    print(f"Name: {name}")
    print(f"Code: {code}")
    print(f"Branch ID Str: {branch_id_str}")
    print(f"Warehouse Type Str: {warehouse_type_str}")
    print(f"Is Active: {is_active}")
    print(f"---------------------------------")


    if not all([name, code, branch_id_str, warehouse_type_str]):
        return jsonify({'success': False, 'message': 'Zorunlu alanlar eksik'}), 400
    if Warehouse.query.filter(Warehouse.code == code, Warehouse.id != warehouse_id).first():
        return jsonify({'success': False, 'message': 'Bu kod başka depoya ait'}), 400

    branch_id = None
    warehouse_type = None

    # Şube ID kontrolü
    try:
        branch_id = int(branch_id_str)
        # --- GÜNCELLEME: session.get kullanıldı ---
        # if not Branch.query.get(branch_id):
        if not db.session.get(Branch, branch_id):
            print(f"HATA: Branch ID {branch_id} bulunamadı.")
            return jsonify({'success': False, 'message': 'Geçersiz şube seçildi.'}), 400
    except (ValueError, TypeError):
        print(f"HATA: Branch ID '{branch_id_str}' integer'a çevrilemedi.")
        return jsonify({'success': False, 'message': 'Geçersiz Şube ID formatı.'}), 400

    # Depo Tipi kontrolü
    try:
        warehouse_type = WarehouseType[warehouse_type_str]
    except KeyError:
        print(f"HATA: Warehouse Type '{warehouse_type_str}' geçerli bir enum key değil.")
        return jsonify({'success': False, 'message': 'Geçersiz Depo Tipi seçildi.'}), 400
    except Exception as e:
        print(f"HATA: Warehouse Type enum çevirme hatası: {e}")
        return jsonify({'success': False, 'message': f'Depo tipi işlenirken hata: {e}'}), 400

    # Veritabanı işlemi
    try:
        old_data = {'name': warehouse.name, 'code': warehouse.code, 'branch_id': warehouse.branch_id, 'type': warehouse.warehouse_type.name, 'active': warehouse.is_active}

        warehouse.name = name
        warehouse.code = code
        warehouse.branch_id = branch_id
        warehouse.warehouse_type = warehouse_type
        warehouse.is_active = is_active

        db.session.commit()

        new_data = {'name': warehouse.name, 'code': warehouse.code, 'branch_id': warehouse.branch_id, 'type': warehouse.warehouse_type.name, 'active': warehouse.is_active}
        log_activity(LogActionType.WAREHOUSE_UPDATE, target_model='Warehouse', target_id=warehouse.id, details={'old': old_data, 'new': new_data})

        message = f"'{name}' deposu güncellendi."
        # Ana depo tipi değiştiyse stok ekleme/çıkarma mantığı buraya eklenebilir (şu an sadece ekleme var add_warehouse'da)

        return jsonify({'success': True, 'message': message})

    except Exception as e:
        db.session.rollback()
        print(f"Veritabanı Hatası (edit_warehouse): {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': f'Veritabanı hatası: {e}'}), 500

@app.route('/delete_branch', methods=['POST'])
@login_required
def delete_branch():
    if current_user.role != UserRole.ADMIN:
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    branch_id = request.form.get('branch_id')
    branch = db.session.get(Branch, branch_id)
    if not branch:
        return jsonify({'success': False, 'message': 'Şube bulunamadı'}), 404

    try:
        branch_name = branch.name
        
        # Kritik Kontrol: Kalıcı silme yapabilmek için tüm bağlı kayıtları kontrol et
        if Warehouse.query.filter_by(branch_id=branch_id).first():
            return jsonify({'success': False, 'message': f"Bu şubeye bağlı DEPOLAR var. Silinemez."}), 400
        if User.query.filter_by(branch_id=branch_id).first():
            return jsonify({'success': False, 'message': f"Bu şubeye bağlı KULLANICILAR var. Silinemez."}), 400

        # KALICI SİLME
        db.session.delete(branch) 
        db.session.commit()

        log_activity(LogActionType.BRANCH_DELETE, target_model='Branch', target_id=branch.id, details={'name': branch_name, 'action': 'permanently_deleted'})
        return jsonify({'success': True, 'message': f"'{branch_name}' şubesi KALICI OLARAK SİLİNDİ."})

    except Exception as e:
        db.session.rollback()
        print(f"Branch Kalıcı Silme Hatası: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası oluştu. Kayıt silinemedi (Bağlı olabilir).'}), 500
        
@app.route('/delete_warehouse', methods=['POST'])
@login_required
def delete_warehouse():
    if not current_user.has_permission('can_manage_warehouses'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    warehouse_id = request.form.get('warehouse_id')
    warehouse = db.session.get(Warehouse, warehouse_id)
    if not warehouse:
        return jsonify({'success': False, 'message': 'Depo bulunamadı'}), 404

    try:
        warehouse_name = warehouse.name
        
        # Kritik Kontrol: Kalıcı silme yapabilmek için tüm bağlı kayıtları kontrol et
        if Stock.query.filter_by(warehouse_id=warehouse_id).first():
            return jsonify({'success': False, 'message': 'Bu depoya ait STOK kayıtları var. Kalıcı olarak silinemez.'}), 400
        if User.query.filter_by(warehouse_id=warehouse_id).first():
            return jsonify({'success': False, 'message': 'Bu depoya atanmış KULLANICILAR var. Kalıcı olarak silinemez.'}), 400
        if StokGiris.query.filter_by(warehouse_id=warehouse_id).first():
            return jsonify({'success': False, 'message': 'Bu depoya ait STOK GİRİŞ fişleri var. Kalıcı olarak silinemez.'}), 400
        # Aktif transfer kontrolü (İsteğe bağlı, ancak tüm transferlerin tamamlanması beklenir)
        if Request.query.filter(or_(Request.from_warehouse_id == warehouse_id, Request.to_warehouse_id == warehouse_id)).first():
            return jsonify({'success': False, 'message': 'Bu depoyla ilgili TALEP/TRANSFER kayıtları var. Kalıcı olarak silinemez.'}), 400

        # KALICI SİLME
        db.session.delete(warehouse) 
        db.session.commit()

        log_activity(LogActionType.WAREHOUSE_DELETE, target_model='Warehouse', target_id=warehouse.id, details={'name': warehouse_name, 'action': 'permanently_deleted'})
        return jsonify({'success': True, 'message': f"'{warehouse_name}' deposu KALICI OLARAK SİLİNDİ."})

    except Exception as e:
        db.session.rollback()
        print(f"Warehouse Kalıcı Silme Hatası: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası oluştu. Kayıt silinemedi (Bağlı olabilir).'}), 500
        
# --- Tedarikçi Yönetimi --- (Loglama eklendi)
@app.route('/tedarikciler')
@login_required
def tedarikciler():
    if not current_user.has_permission('can_view_suppliers'):
        flash('Yetkiniz yok.', 'danger'); return redirect(url_for('dashboard'))
    tedarikciler_list = Tedarikci.query.filter_by(is_active=True).order_by(Tedarikci.firma_adi).all()
    return render_template('tedarikciler.html', tedarikciler=tedarikciler_list)

@app.route('/tedarikciler/add', methods=['POST'])
@login_required
def add_tedarikci():
    if not current_user.has_permission('can_add_suppliers'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    firma_adi = request.form.get('firma_adi')
    if not firma_adi:
        return jsonify({'success': False, 'message': 'Firma Adı zorunludur'}), 400
    if Tedarikci.query.filter(func.lower(Tedarikci.firma_adi) == func.lower(firma_adi)).first():
        return jsonify({'success': False, 'message': 'Bu firma adı zaten kayıtlı'}), 400
        
    try:
        tedarikci = Tedarikci(
            firma_adi=firma_adi,
            yetkili_kisi=request.form.get('yetkili_kisi'),
            telefon=request.form.get('telefon'),
            email=request.form.get('email'),
            adres=request.form.get('adres')
        )
        db.session.add(tedarikci)
        db.session.commit()
        log_activity(LogActionType.SUPPLIER_CREATE, target_model='Tedarikci', target_id=tedarikci.id, details={'firma_adi': firma_adi})
        return jsonify({'success': True, 'message': f"'{firma_adi}' eklendi."})
    except Exception as e:
        db.session.rollback()
        print(f"Add Supplier Error: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası.'}), 500

@app.route('/tedarikciler/edit', methods=['POST'])
@login_required
def edit_tedarikci():
    if not current_user.has_permission('can_edit_suppliers'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    
    tedarikci_id = request.form.get('tedarikci_id')
    tedarikci = db.session.get(Tedarikci, tedarikci_id)
    if not tedarikci:
        return jsonify({'success': False, 'message': 'Tedarikçi bulunamadı'}), 404

    firma_adi = request.form.get('firma_adi')
    is_active = request.form.get('is_active') == 'true'

    if not firma_adi:
        return jsonify({'success': False, 'message': 'Firma Adı zorunludur'}), 400
    if Tedarikci.query.filter(func.lower(Tedarikci.firma_adi) == func.lower(firma_adi), Tedarikci.id != tedarikci_id).first():
        return jsonify({'success': False, 'message': 'Bu firma adı başka tedarikçiye ait'}), 400
        
    try:
        old_data = {'firma_adi': tedarikci.firma_adi, 'active': tedarikci.is_active}
        
        tedarikci.firma_adi = firma_adi
        tedarikci.yetkili_kisi = request.form.get('yetkili_kisi')
        tedarikci.telefon = request.form.get('telefon')
        tedarikci.email = request.form.get('email')
        tedarikci.adres = request.form.get('adres')
        tedarikci.is_active = is_active
        
        db.session.commit()
        
        new_data = {'firma_adi': tedarikci.firma_adi, 'active': tedarikci.is_active}
        log_activity(LogActionType.SUPPLIER_UPDATE, target_model='Tedarikci', target_id=tedarikci.id, details={'old': old_data, 'new': new_data})
        return jsonify({'success': True, 'message': f"'{firma_adi}' güncellendi."})
    except Exception as e:
        db.session.rollback()
        print(f"Edit Supplier Error: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası.'}), 500

@app.route('/tedarikciler/delete', methods=['POST'])
@login_required
def delete_tedarikci():
    if not current_user.has_permission('can_delete_suppliers'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    tedarikci_id = request.form.get('tedarikci_id')
    tedarikci = db.session.get(Tedarikci, tedarikci_id)
    if not tedarikci:
        return jsonify({'success': False, 'message': 'Tedarikçi bulunamadı'}), 404

    try:
        # İlişkili kayıt kontrolünü kaldırıyoruz.
        # Kalıcı silme (db.session.delete) yerine pasifleştirme yapıyoruz.
        firma_adi = tedarikci.firma_adi
        tedarikci.is_active = False
        db.session.commit()

        # Log tipini ve mesajı güncelliyoruz.
        log_activity(LogActionType.SUPPLIER_DEACTIVATE, 
                     target_model='Tedarikci', 
                     target_id=tedarikci.id, 
                     details={'firma_adi': firma_adi, 'action': 'deactivated'})
        
        return jsonify({'success': True, 'message': f"'{firma_adi}' tedarikçisi pasifleştirildi."})

    except Exception as e:
        db.session.rollback()
        print(f"Tedarikçi Pasifleştirme Hatası: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası oluştu.'}), 500

# --- Cari Kart Yönetimi --- (Loglama eklendi)
@app.route('/cariler')
@login_required
def cariler():
    if not current_user.has_permission('can_view_cariler'):
        flash('Yetkiniz yok.', 'danger'); return redirect(url_for('dashboard'))
    cariler_list = CariKart.query.filter_by(is_active=True).order_by(CariKart.ad_soyad).all()
    return render_template('cariler.html', cariler=cariler_list, cari_tipleri=CariTip) # cari_tipleri enum'ı gönderilir

@app.route('/cariler/add', methods=['POST'])
@login_required
def add_cari():
    if not current_user.has_permission('can_add_cariler'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
        
    ad_soyad = request.form.get('ad_soyad')
    tip_str = request.form.get('tip') # Formdan HASTA, PERSONEL gibi key gelir
    telefon = request.form.get('telefon')
    
    if not ad_soyad or not tip_str:
        return jsonify({'success': False, 'message': 'Ad Soyad ve Cari Tipi zorunludur'}), 400
        
    try:
        tip_enum = CariTip[tip_str]
        cari = CariKart(ad_soyad=ad_soyad, tip=tip_enum, telefon=telefon)
        db.session.add(cari)
        db.session.commit()
        log_activity(LogActionType.CARI_CREATE, target_model='CariKart', target_id=cari.id, details={'ad_soyad': ad_soyad, 'tip': tip_enum.value})
        return jsonify({'success': True, 'message': f"'{ad_soyad}' eklendi."})
    except KeyError:
        return jsonify({'success': False, 'message': 'Geçersiz Cari Tipi'}), 400
    except Exception as e:
        db.session.rollback()
        print(f"Add Cari Error: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası.'}), 500

@app.route('/cariler/edit', methods=['POST'])
@login_required
def edit_cari():
    if not current_user.has_permission('can_edit_cariler'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
        
    cari_id = request.form.get('cari_id')
    cari = db.session.get(CariKart, cari_id)
    if not cari:
        return jsonify({'success': False, 'message': 'Cari kart bulunamadı'}), 404

    ad_soyad = request.form.get('ad_soyad')
    tip_str = request.form.get('tip') # Formdan HASTA, PERSONEL gibi key gelir
    telefon = request.form.get('telefon')
    is_active = request.form.get('is_active') == 'true'

    if not ad_soyad or not tip_str:
        return jsonify({'success': False, 'message': 'Ad Soyad ve Cari Tipi zorunludur'}), 400
        
    try:
        old_data = {'ad_soyad': cari.ad_soyad, 'tip': cari.tip.value, 'tel': cari.telefon, 'active': cari.is_active}
        
        tip_enum = CariTip[tip_str]
        cari.ad_soyad = ad_soyad
        cari.tip = tip_enum
        cari.telefon = telefon
        cari.is_active = is_active
        
        db.session.commit()
        
        new_data = {'ad_soyad': cari.ad_soyad, 'tip': cari.tip.value, 'tel': cari.telefon, 'active': cari.is_active}
        log_activity(LogActionType.CARI_UPDATE, target_model='CariKart', target_id=cari.id, details={'old': old_data, 'new': new_data})
        return jsonify({'success': True, 'message': f"'{ad_soyad}' güncellendi."})
    except KeyError:
        return jsonify({'success': False, 'message': 'Geçersiz Cari Tipi'}), 400
    except Exception as e:
        db.session.rollback()
        print(f"Edit Cari Error: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası.'}), 500

@app.route('/cariler/delete', methods=['POST'])
@login_required
def delete_cari():
    if not current_user.has_permission('can_delete_cariler'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    cari_id = request.form.get('cari_id')
    cari = db.session.get(CariKart, cari_id)
    if not cari:
        return jsonify({'success': False, 'message': 'Cari kart bulunamadı'}), 404

    try:
        # İlişkili kayıt kontrolünü kaldırıyoruz.
        # Kalıcı silme (db.session.delete) yerine pasifleştirme yapıyoruz.
        ad_soyad = cari.ad_soyad
        cari.is_active = False
        db.session.commit()

        # Log tipini ve mesajı güncelliyoruz.
        log_activity(LogActionType.CARI_DEACTIVATE, 
                     target_model='CariKart', 
                     target_id=cari.id, 
                     details={'ad_soyad': ad_soyad, 'action': 'deactivated'})
        
        return jsonify({'success': True, 'message': f"'{ad_soyad}' cari kartı pasifleştirildi."})

    except Exception as e:
        db.session.rollback()
        print(f"Cari Pasifleştirme Hatası: {e}")
        traceback.print_exc()
        return jsonify({'success': False, 'message': 'Veritabanı hatası oluştu.'}), 500

# --- Stok Girişi --- (Loglama eklendi)
@app.route('/stok-girisi')
@login_required
def stok_girisi():
    if not current_user.has_permission('can_view_stock_entry'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('dashboard'))
    warehouses = get_user_warehouses()
    products = Product.query.filter_by(is_active=True).order_by(Product.name).all()
    tedarikciler = Tedarikci.query.filter_by(is_active=True).order_by(Tedarikci.firma_adi).all()
    return render_template('stok_girisi.html', warehouses=warehouses, products=products, tedarikciler=tedarikciler)

@app.route('/stok-girisi/add', methods=['POST'])
@login_required
def add_stok_girisi():
    if not current_user.has_permission('can_add_stock_entry'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    try:
        tedarikci_id_str = request.form.get('tedarikci_id')
        warehouse_id_str = request.form.get('warehouse_id')
        is_faturali_str = request.form.get('is_faturali')
        fis_no = request.form.get('fis_no', '').strip() or None
        fatura_tarihi_str = request.form.get('fatura_tarihi')
        aciklama = request.form.get('aciklama')
        items_json_str = request.form.get('items_json')
        invoice_file = request.files.get('invoice_file')

        if not tedarikci_id_str or not warehouse_id_str or not items_json_str: return jsonify({'success': False, 'message': 'Zorunlu alanlar eksik'}), 400
        try:
            tedarikci_id = int(tedarikci_id_str); warehouse_id = int(warehouse_id_str)
            items = json.loads(items_json_str); is_faturali = is_faturali_str == 'true'
        except (ValueError, json.JSONDecodeError): return jsonify({'success': False, 'message': 'Geçersiz veri formatı.'}), 400
        if not items: return jsonify({'success': False, 'message': 'En az bir ürün eklemelisiniz'}), 400
        if not can_access_warehouse(warehouse_id): return jsonify({'success': False, 'message': 'Seçilen depoya giriş yetkiniz yok.'}), 403
        fatura_tarihi = None
        if fatura_tarihi_str:
            try: fatura_tarihi = datetime.strptime(fatura_tarihi_str, '%Y-%m-%d').date()
            except ValueError: return jsonify({'success': False, 'message': 'Geçersiz Fatura Tarihi formatı (YYYY-AA-GG).'}), 400
        if is_faturali:
            if not fis_no: return jsonify({'success': False, 'message': 'Faturalı giriş için Fatura No zorunludur'}), 400
            if StokGiris.query.filter_by(fis_no=fis_no, is_faturali=True).first(): return jsonify({'success': False, 'message': f'{fis_no} numaralı fatura zaten kayıtlı.'}), 400
        else:
            if not fis_no: fis_no = generate_fis_no()
        saved_file_path = None
        if invoice_file and invoice_file.filename:
            filename = secure_filename(invoice_file.filename)
            unique_prefix = fis_no if fis_no else datetime.now().strftime('%Y%m%d%H%M%S')
            base, ext = os.path.splitext(filename)
            unique_filename = f"{unique_prefix}_{base}{ext}"[:250]
            saved_file_path_relative = os.path.join('invoices', unique_filename)
            saved_file_path_full = os.path.join(app.config['UPLOAD_FOLDER'], unique_filename)
            try: invoice_file.save(saved_file_path_full); saved_file_path = saved_file_path_relative
            except Exception as e: print(f"Dosya kaydetme hatası: {e}"); return jsonify({'success': False, 'message': f'Fatura dosyası kaydedilemedi: {str(e)}'}), 500

        # DÜZELTME: tarih alanına UTC zamanı kaydedildi.
        yeni_giris = StokGiris(fis_no=fis_no, is_faturali=is_faturali, tarih=datetime.utcnow(), fatura_tarihi=fatura_tarihi, aciklama=aciklama, tedarikci_id=tedarikci_id, warehouse_id=warehouse_id, created_by=current_user.id, invoice_file_path=saved_file_path)
        db.session.add(yeni_giris); db.session.flush()

        newly_added_product_ids = [] # Log için
        stock_updates = [] # Log için

        for item_data in items:
            is_new = item_data.get('is_new', False)
            product_id = item_data.get('product_id')
            quantity, birim, kutu_icerigi, kdv_orani = int(item_data['quantity']), item_data['unit'], item_data.get('kutu_icerigi'), int(item_data.get('kdv_orani', 0))
            alis_fiyati_str, batch_number, expiry_date_str = item_data.get('alis_fiyati', '0'), item_data.get('batch_number'), item_data.get('expiry_date')
            if quantity <= 0: continue
            try: alis_fiyati = Decimal(alis_fiyati_str) if alis_fiyati_str else None
            except: raise ValueError(f"Geçersiz Alış Fiyatı: {alis_fiyati_str}")
            expiry_date = datetime.strptime(expiry_date_str, '%Y-%m-%d').date() if expiry_date_str else None

            if is_new:
                new_name, new_barcode, new_unit = item_data['product_name'], item_data.get('barcode'), item_data['new_unit']
                if not new_name or not new_unit: raise ValueError("Yeni ürün için Ad ve Birim zorunludur.")
                if new_barcode and Product.query.filter_by(barcode=new_barcode).first(): raise ValueError(f"Barkod ({new_barcode}) zaten kayıtlı.")
                if not new_barcode:
                    new_barcode = "869" + ''.join(random.choices(string.digits, k=10))
                    while Product.query.filter_by(barcode=new_barcode).first():
                        new_barcode = "869" + ''.join(random.choices(string.digits, k=10))
                product = Product(name=new_name, barcode=new_barcode, unit=new_unit, critical_stock=10, max_stock=100); db.session.add(product); db.session.flush(); product_id = product.id
                newly_added_product_ids.append(product_id) # Log için
                print(f"Yeni ürün eklendi: {new_name} (ID: {product_id})")
                # --- GÜNCELLEME --- Sadece Merkezi Ana Depolara ekle
                for mw in Warehouse.query.filter_by(warehouse_type=WarehouseType.CENTRAL_MAIN, is_active=True).all():
                    if not Stock.query.filter_by(product_id=product.id, warehouse_id=mw.id).first():
                        db.session.add(Stock(product_id=product.id, warehouse_id=mw.id, quantity=0))
            else:
                product = Product.query.get(product_id)
                if not product or not product.is_active: raise ValueError(f"Ürün ID {product_id} geçersiz veya pasif.")

            db.session.add(StokGirisItem(stok_giris_id=yeni_giris.id, product_id=product_id, quantity=quantity, birim=birim, kutu_icerigi=kutu_icerigi, alis_fiyati=alis_fiyati, kdv_orani=kdv_orani, batch_number=batch_number, expiry_date=expiry_date))
            total_adet = quantity * (kutu_icerigi or 1) if birim == 'Kutu' else quantity
            stock = Stock.query.filter_by(product_id=product_id, warehouse_id=warehouse_id, batch_number=batch_number, expiry_date=expiry_date).first()
            if stock: stock.quantity += total_adet; stock_updates.append({'id': stock.id, 'change': total_adet}) # Log için
            else:
                new_stock = Stock(product_id=product_id, warehouse_id=warehouse_id, quantity=total_adet, batch_number=batch_number, expiry_date=expiry_date)
                db.session.add(new_stock); db.session.flush(); stock_updates.append({'id': new_stock.id, 'change': total_adet}) # Log için

        db.session.commit()
        # --- LOGGING ADDED ---
        log_activity(
            LogActionType.STOCK_ENTRY_CREATE, target_model='StokGiris', target_id=yeni_giris.id,
            details={
                'fis_no': fis_no, 'warehouse_id': warehouse_id, 'tedarikci_id': tedarikci_id,
                'item_count': len(items), 'new_products': newly_added_product_ids, 'stock_updates': stock_updates
            }
        )
        flash(f'{fis_no} numaralı stok girişi kaydedildi.', 'success')
        return jsonify({'success': True, 'message': f'{fis_no} numaralı stok girişi kaydedildi.'})
    except ValueError as ve: db.session.rollback(); return jsonify({'success': False, 'message': f'Veri hatası: {str(ve)}'}), 400
    except Exception as e: db.session.rollback(); print(f"Stok Giriş Hatası: {e}"); traceback.print_exc(); return jsonify({'success': False, 'message': f'Beklenmedik bir hata oluştu: {str(e)}'}), 500
# --- YENİ: Stok Sayım Yönetimi ---

@app.route('/stock-counts')
@login_required
def stock_counts():
    if not current_user.has_permission('can_view_stocks'): 
        flash('Bu sayfaya erişim yetkiniz yok.', 'danger'); return redirect(url_for('dashboard'))
    
    query = StockCount.query.options(db.joinedload(StockCount.warehouse))
    user_warehouse_ids = [w.id for w in get_user_warehouses()]
    
    if current_user.role != UserRole.ADMIN:
        query = query.filter(StockCount.warehouse_id.in_(user_warehouse_ids))
        
    counts_list = query.order_by(StockCount.start_date.desc()).all()
    warehouses_for_form = get_user_warehouses()
    
    return render_template('stock_counts.html', 
                           counts=counts_list, 
                           warehouses=warehouses_for_form,
                           SayimStatus=SayimStatus)

@app.route('/stock-counts/start', methods=['POST'])
@login_required
def start_stock_count():
    if not current_user.has_permission('can_adjust_stocks'): 
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
        
    try:
        warehouse_id = request.form.get('warehouse_id', type=int)
        description = request.form.get('description', '').strip()
        
        if not warehouse_id:
            return jsonify({'success': False, 'message': 'Depo seçimi zorunludur'}), 400
        
        if not can_access_warehouse(warehouse_id):
            return jsonify({'success': False, 'message': 'Seçilen depoda sayım başlatma yetkiniz yok'}), 403
            
        if StockCount.query.filter_by(warehouse_id=warehouse_id, status=SayimStatus.PENDING).first():
            return jsonify({'success': False, 'message': 'Bu depoda zaten devam eden bir sayım var. Önce onu tamamlayın.'}), 400

        count_obj = StockCount(
            count_no=generate_count_no(),
            warehouse_id=warehouse_id,
            description=description,
            created_by=current_user.id,
            status=SayimStatus.PENDING
            # DÜZELTME: start_date alanı için sadece tarih değil, tam UTC zamanı kaydedildi.
            , start_date=datetime.utcnow() 
        )
        db.session.add(count_obj); db.session.flush()

        current_stocks = Stock.query.filter(Stock.warehouse_id == warehouse_id, Stock.quantity > 0).all()
        for stock in current_stocks:
            db.session.add(StockCountItem(
                stock_count_id=count_obj.id,
                product_id=stock.product_id,
                system_quantity=stock.quantity,
                counted_quantity=stock.quantity, # Sayım başlatılırken sayım miktarı sistem miktarıyla aynı set edildi.
                batch_number=stock.batch_number,
                expiry_date=stock.expiry_date
            ))
            
        db.session.commit()
        
        log_activity(LogActionType.STOCK_COUNT_START, target_model='StockCount', target_id=count_obj.id, 
                     details={'count_no': count_obj.count_no, 'warehouse_id': warehouse_id, 'item_count': len(current_stocks), 'action': 'start_count'})
                        
        return jsonify({'success': True, 'message': f'Stok sayım fişi {count_obj.count_no} başarıyla oluşturuldu.', 'count_id': count_obj.id})

    except Exception as e:
        db.session.rollback()
        traceback.print_exc()
        return jsonify({'success': False, 'message': f'Sayım başlatma hatası: {str(e)}'}), 500


@app.route('/stock-counts/detail/<int:count_id>')
@login_required
def stock_count_detail(count_id):
    # Hata veren joinedload ifadesini kaldırın
    # count_obj = StockCount.query.options(db.joinedload(StockCount.items).joinedload(StockCountItem.product)).get_or_404(count_id) 
    
    # Doğru sorgulama: Items ilişkisi dynamic olduğu için joinedload kullanılamaz.
    count_obj = db.session.get(StockCount, count_id)
    if not count_obj: # Geri dönüş (404)
        flash('Sayım fişi bulunamadı.', 'danger')
        return redirect(url_for('stock_counts'))

    if not can_access_warehouse(count_obj.warehouse_id):
        flash('Bu sayım detayını görme yetkiniz yok.', 'danger'); return redirect(url_for('stock_counts'))
        
    # Sayım fişine ait olmayan ürünler listesi (form için)
    # Fişte olan ürün ID'lerini çek
    counted_product_ids = [item.product_id for item in count_obj.items.all()]
    
    # Fişte olmayan aktif ürünleri çek
    products_for_add = Product.query.filter(
        Product.is_active == True,
        Product.id.notin_(counted_product_ids)
    ).order_by(Product.name).all()
        
    return render_template('stock_count_detail.html', count=count_obj, products=products_for_add)

# --- YENİ EKLENEN ROUTE: Sayıma Yeni Kalem Ekleme ---
@app.route('/stock-counts/add-new-item/<int:count_id>', methods=['POST'])
@login_required
def add_new_count_item(count_id):
    """
    Sayım başladıktan sonra fişte olmayan bir ürünü (0 sistem stoku ile) sayım fişine ekler.
    Bu, sayım sırasında depoda sonradan bulunan ürünler içindir.
    """
    if not current_user.has_permission('can_adjust_stocks'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    try:
        data = request.form
        product_id = data.get('product_id', type=int)
        counted_quantity = data.get('counted_quantity', type=int) # Yeni eklenen sayım miktarı
        batch_number = data.get('batch_number') or None
        expiry_date_str = data.get('expiry_date') or None
        
        # 1. Sayım fişi ve yetki kontrolü
        count = db.session.get(StockCount, count_id)
        if not count or not can_access_warehouse(count.warehouse_id):
            return jsonify({"success": False, "message": "Sayım fişi bulunamadı veya yetkiniz yok"}), 404
        
        if count.status not in [SayimStatus.PENDING, SayimStatus.IN_PROGRESS]:
            return jsonify({"success": False, "message": "Sayım tamamlanmış, yeni kalem eklenemez"}), 400

        # 2. Ürün ve miktar kontrolü
        product = db.session.get(Product, product_id)
        if not product or not product.is_active:
            return jsonify({"success": False, "message": "Ürün bulunamadı veya pasif"}), 404
        
        if counted_quantity is None or counted_quantity < 0:
            return jsonify({"success": False, "message": "Geçerli bir sayım miktarı girin (Min: 0)."}), 400

        expiry_date = datetime.strptime(expiry_date_str, '%Y-%m-%d').date() if expiry_date_str else None


        # 3. Aynı parti/SKT kombinasyonu zaten fişte var mı kontrolü
        existing_item = StockCountItem.query.filter_by(
            stock_count_id=count_id,
            product_id=product_id,
            batch_number=batch_number,
            expiry_date=expiry_date
        ).first()

        if existing_item:
            # Varsa, sadece sayım miktarını topla
            existing_item.counted_quantity += counted_quantity
            db.session.commit()
            new_item_id = existing_item.id
        else:
            # Yoksa, yeni kalem oluştur (Sistem Stoğu: 0)
            new_item = StockCountItem(
                stock_count_id=count_id,
                product_id=product_id,
                system_quantity=0,  # Fişe yeni eklendiği için sistem stoğu 0
                counted_quantity=counted_quantity,
                batch_number=batch_number,
                expiry_date=expiry_date
            )
            db.session.add(new_item)
            db.session.commit()
            new_item_id = new_item.id

        # Durumu PENDING'den IN_PROGRESS'e geçir (eğer henüz geçmediyse)
        if count.status == SayimStatus.PENDING:
            count.status = SayimStatus.IN_PROGRESS
            db.session.commit()

        # --- Başarılı yanıt için Güncel Veri ---
        updated_item = db.session.get(StockCountItem, new_item_id)
        
        return_item = {
            "id": updated_item.id,
            "product_name": product.name,
            "barcode": product.barcode,
            "unit": product.unit,
            "system_quantity": updated_item.system_quantity,
            "counted_quantity": updated_item.counted_quantity,
            "batch_number": updated_item.batch_number,
            "expiry_date": updated_item.expiry_date.strftime('%Y-%m-%d') if updated_item.expiry_date else None,
            "difference": updated_item.counted_quantity - updated_item.system_quantity
        }
        
        log_activity(
            LogActionType.STOCK_COUNT_ADD_ITEM, target_model='StockCountItem', target_id=new_item_id,
            details={'count_no': count.count_no, 'product_name': product.name, 'qty': counted_quantity, 'action': 'add_new_item'}
        )
        
        return jsonify({
            "success": True, 
            "message": f"'{product.name}' fişe başarıyla eklendi.",
            "item": return_item
        })

    except Exception as e:
        db.session.rollback()
        traceback.print_exc()
        return jsonify({"success": False, "message": f"Sunucu Hatası: {str(e)}"}), 500
# --- /YENİ EKLENEN ROUTE ---

@app.route('/stock-counts/save-counts/<int:count_id>', methods=['POST'])
@login_required
def save_stock_counts(count_id):
    if not current_user.has_permission('can_adjust_stocks'): 
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
        
    count_obj = db.session.get(StockCount, count_id)
    if not count_obj or not can_access_warehouse(count_obj.warehouse_id):
        return jsonify({'success': False, 'message': 'Sayım fişi bulunamadı veya yetkiniz yok'}), 404
        
    if count_obj.status in [SayimStatus.COMPLETED, SayimStatus.APPLIED]:
        return jsonify({'success': False, 'message': 'Sayım zaten tamamlanmış veya uygulanmış.'}), 400

    try:
        counts_data = request.json
        updated_items_count = 0
        
        for item_id_str, counted_qty in counts_data.items():
            try:
                item_id = int(item_id_str)
                counted_quantity = int(counted_qty)
            except (ValueError, TypeError):
                continue
                
            item = db.session.get(StockCountItem, item_id)
            if item:
                item.counted_quantity = counted_quantity
                updated_items_count += 1
        
        # Sayım durumu IN_PROGRESS olarak güncellenir
        old_status = count_obj.status.value
        if count_obj.status == SayimStatus.PENDING:
            count_obj.status = SayimStatus.IN_PROGRESS
        
        db.session.commit()
        
        log_activity(LogActionType.STOCK_COUNT_SAVE, target_model='StockCount', target_id=count_obj.id, 
                     details={'count_no': count_obj.count_no, 'warehouse_id': count_obj.warehouse_id, 'updated_items': updated_items_count, 'action': 'save_counts'})

        return jsonify({'success': True, 'message': f'{updated_items_count} adet sayım verisi kaydedildi.', 'new_status': count_obj.status.name})
        
    except Exception as e:
        db.session.rollback()
        traceback.print_exc()
        return jsonify({'success': False, 'message': f'Sayım verisi kaydetme hatası: {str(e)}'}), 500

@app.route('/stock-counts/complete/<int:count_id>', methods=['POST'])
@login_required
def complete_stock_count(count_id):
    if not current_user.has_permission('can_adjust_stocks'): 
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
        
    count_obj = db.session.get(StockCount, count_id)
    if not count_obj or not can_access_warehouse(count_obj.warehouse_id):
        return jsonify({'success': False, 'message': 'Sayım fişi bulunamadı veya yetkiniz yok'}), 404
        
    if count_obj.status in [SayimStatus.COMPLETED, SayimStatus.APPLIED]:
        return jsonify({'success': False, 'message': 'Sayım zaten tamamlanmış veya uygulanmış.'}), 400
        
    try:
        count_obj.status = SayimStatus.COMPLETED
        # DÜZELTME: end_date alanına UTC zamanı kaydedildi.
        count_obj.end_date = datetime.utcnow()
        db.session.commit()
        
        log_activity(LogActionType.STOCK_COUNT_COMPLETE, target_model='StockCount', target_id=count_obj.id, 
                     details={'count_no': count_obj.count_no, 'warehouse_id': count_obj.warehouse_id, 'action': 'completed'})

        return jsonify({'success': True, 'message': 'Sayım tamamlandı. Farklar görünür hale geldi.'})
        
    except Exception as e:
        db.session.rollback()
        traceback.print_exc()
        return jsonify({'success': False, 'message': f'Sayım tamamlama hatası: {str(e)}'}), 500


@app.route('/stock-counts/apply-differences/<int:count_id>', methods=['POST'])
@login_required
def apply_stock_differences(count_id):
    if not current_user.has_permission('can_adjust_stocks'): 
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    count_obj = db.session.get(StockCount, count_id)
    if not count_obj or not can_access_warehouse(count_obj.warehouse_id):
        return jsonify({'success': False, 'message': 'Sayım fişi bulunamadı veya yetkiniz yok'}), 404
        
    if count_obj.status != SayimStatus.COMPLETED:
        return jsonify({'success': False, 'message': 'Farklar sadece tamamlanmış sayımlarda uygulanabilir.'}), 400
        
    try:
        updated_stock_count = 0
        difference_log = []
        
        for item in count_obj.items.all():
            diff = item.difference
            if diff is not None and diff != 0:
                # Partisi ve SKT'si eşleşen mevcut stok kaydını bul
                current_stock_record = Stock.query.filter_by(
                    warehouse_id=count_obj.warehouse_id,
                    product_id=item.product_id,
                    batch_number=item.batch_number,
                    expiry_date=item.expiry_date
                ).first()
                
                if current_stock_record:
                    # Kayıt varsa: Miktarını sayılan miktar ile değiştir (SET işlemi)
                    current_stock_record.quantity = item.counted_quantity
                    # DÜZELTME: updated_at'e UTC zamanı kaydedildi.
                    current_stock_record.updated_at = datetime.utcnow() 
                    updated_stock_count += 1
                    difference_log.append({
                        'product_id': item.product_id,
                        'batch': item.batch_number,
                        'old_qty': item.system_quantity, 
                        'new_qty': item.counted_quantity, 
                        'diff': diff
                    })
                elif item.counted_quantity > 0:
                    # Kayıt yoksa ve sayılan miktar pozitifse: Yeni stok kaydı oluştur (Sayım sırasında bulunan yeni parti/SKT)
                    new_stock_record = Stock(
                        warehouse_id=count_obj.warehouse_id,
                        product_id=item.product_id,
                        quantity=item.counted_quantity,
                        batch_number=item.batch_number,
                        expiry_date=item.expiry_date
                    )
                    db.session.add(new_stock_record)
                    updated_stock_count += 1
                    difference_log.append({
                        'product_id': item.product_id,
                        'batch': item.batch_number,
                        'old_qty': 0, # Sistemde yoktu (0 kabul ediliyor)
                        'new_qty': item.counted_quantity, 
                        'diff': diff
                    })


        count_obj.status = SayimStatus.APPLIED
        db.session.commit()

        log_activity(LogActionType.STOCK_COUNT_APPLIED, target_model='StockCount', target_id=count_obj.id, 
                     details={'count_no': count_obj.count_no, 'warehouse_id': count_obj.warehouse_id, 'updated_stocks': updated_stock_count, 'action': 'apply_differences', 'differences': difference_log})

        return jsonify({'success': True, 'message': f'{updated_stock_count} farklılık başarıyla uygulandı.'})
        
    except Exception as e:
        db.session.rollback()
        traceback.print_exc()
        return jsonify({'success': False, 'message': f'Farkları uygulama hatası: {str(e)}'}), 500

# --- API Rotaları ---
# app.py dosyasına eklenecek yeni rotalar:
# --- Transfer Takip için API Route'ları ---

@app.route('/api/transfer_request_items/<int:request_id>')
@login_required
def api_transfer_request_items(request_id):
    """Transfer talebi ürünlerini getirir"""
    try:
        transfer_request = db.session.get(Request, request_id)
        if not transfer_request:
            return jsonify({'success': False, 'message': 'Transfer talebi bulunamadı'}), 404
        
        # Yetki kontrolü
        user_warehouse_ids = [w.id for w in get_user_warehouses()]
        if (current_user.role != UserRole.ADMIN and 
            transfer_request.from_warehouse_id not in user_warehouse_ids and 
            transfer_request.to_warehouse_id not in user_warehouse_ids):
            return jsonify({'success': False, 'message': 'Bu transferi görüntüleme yetkiniz yok'}), 403
        
        items = []
        for item in transfer_request.items:
            items.append({
                'id': item.id,
                'product_id': item.product_id,
                'product_name': item.product.name if item.product else 'Bilinmiyor',
                'barcode': item.product.barcode if item.product else '',
                'requested_quantity': item.quantity,
                'transfer_quantity': item.transfer_quantity or 0,
                'unit': item.product.unit if item.product else ''
            })
        
        return jsonify({
            'success': True, 
            'items': items,
            'request_no': transfer_request.request_no
        })
        
    except Exception as e:
        print(f"Transfer request items error: {e}")
        return jsonify({'success': False, 'message': 'Ürün listesi alınamadı'}), 500

@app.route('/api/transfer/start', methods=['POST'])
@login_required
def api_transfer_start():
    """Transferi başlat"""
    if not current_user.has_permission('can_start_transfers'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    
    try:
        data = request.get_json()
        request_id = data.get('request_id')
        
        if not request_id:
            return jsonify({'success': False, 'message': 'Talep ID gerekli'}), 400
        
        transfer_request = db.session.get(Request, request_id)
        if not transfer_request:
            return jsonify({'success': False, 'message': 'Transfer talebi bulunamadı'}), 404
        
        # Yetki kontrolü
        if not can_access_warehouse(transfer_request.from_warehouse_id):
            return jsonify({'success': False, 'message': 'Kaynak depoya erişim yetkiniz yok'}), 403
        
        # Durum kontrolü
        if transfer_request.status != Status.APPROVED:
            return jsonify({'success': False, 'message': 'Sadece onaylanmış transferler başlatılabilir'}), 400
        
        # Stok kontrolü
        for item in transfer_request.items:
            total_stock = db.session.query(func.sum(Stock.quantity)).filter(
                Stock.product_id == item.product_id, 
                Stock.warehouse_id == transfer_request.from_warehouse_id
            ).scalar() or 0
            
            if total_stock < item.quantity:
                product_name = item.product.name if item.product else 'Ürün'
                return jsonify({
                    'success': False, 
                    'message': f"'{product_name}' için stok yetersiz (Mevcut: {total_stock}, Gerekli: {item.quantity})"
                }), 400
        
        # Transferi başlat
        transfer_request.status = Status.IN_TRANSFER
        transfer_request.updated_at = datetime.utcnow()
        db.session.commit()
        
        log_activity(
            LogActionType.TRANSFER_START, 
            target_model='Request', 
            target_id=transfer_request.id,
            details={'request_no': transfer_request.request_no}
        )
        
        return jsonify({'success': True, 'message': 'Transfer başlatıldı'})
        
    except Exception as e:
        db.session.rollback()
        print(f"Transfer start error: {e}")
        return jsonify({'success': False, 'message': 'Transfer başlatma hatası'}), 500

@app.route('/api/transfer/deliver', methods=['POST'])
@login_required
def api_transfer_deliver():
    """Teslimatı onayla ve stokları güncelle"""
    if not current_user.has_permission('can_confirm_delivery'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    
    try:
        data = request.get_json()
        request_id = data.get('request_id')
        
        if not request_id:
            return jsonify({'success': False, 'message': 'Talep ID gerekli'}), 400
        
        transfer_request = db.session.get(Request, request_id)
        if not transfer_request:
            return jsonify({'success': False, 'message': 'Transfer talebi bulunamadı'}), 404
        
        # Yetki kontrolü (hedef depo)
        user_warehouse_ids = [w.id for w in get_user_warehouses()]
        if transfer_request.to_warehouse_id not in user_warehouse_ids:
            return jsonify({'success': False, 'message': 'Bu transferi teslim alma yetkiniz yok'}), 403
        
        # Durum kontrolü
        if transfer_request.status != Status.IN_TRANSFER:
            return jsonify({'success': False, 'message': 'Sadece transfer edilen talepler teslim alınabilir'}), 400
        
        # Stok transfer işlemi
        stock_changes = []
        
        for item in transfer_request.items:
            product_id = item.product_id
            required_quantity = item.quantity
            
            # Kaynak depodan FIFO ile stok düş
            source_stocks = Stock.query.filter(
                Stock.product_id == product_id,
                Stock.warehouse_id == transfer_request.from_warehouse_id,
                Stock.quantity > 0
            ).order_by(Stock.expiry_date.asc().nullsfirst()).all()
            
            if not source_stocks:
                product_name = item.product.name if item.product else 'Ürün'
                return jsonify({
                    'success': False, 
                    'message': f"'{product_name}' için kaynak depoda stok bulunamadı"
                }), 400
            
            total_available = sum(s.quantity for s in source_stocks)
            if total_available < required_quantity:
                product_name = item.product.name if item.product else 'Ürün'
                return jsonify({
                    'success': False, 
                    'message': f"'{product_name}' için kaynak depoda yeterli stok yok (Mevcut: {total_available}, Gerekli: {required_quantity})"
                }), 400
            
            transferred = 0
            for src_stock in source_stocks:
                if transferred >= required_quantity:
                    break
                    
                amount = min(required_quantity - transferred, src_stock.quantity)
                if amount <= 0:
                    continue
                
                # Hedef depoya stok ekle
                target_stock = Stock.query.filter_by(
                    product_id=product_id,
                    warehouse_id=transfer_request.to_warehouse_id,
                    batch_number=src_stock.batch_number,
                    expiry_date=src_stock.expiry_date
                ).first()
                
                if target_stock:
                    target_stock.quantity += amount
                    stock_changes.append({
                        'type': 'update', 
                        'id': target_stock.id, 
                        'product_id': product_id,
                        'change': amount
                    })
                else:
                    new_stock = Stock(
                        product_id=product_id,
                        warehouse_id=transfer_request.to_warehouse_id,
                        quantity=amount,
                        batch_number=src_stock.batch_number,
                        expiry_date=src_stock.expiry_date
                    )
                    db.session.add(new_stock)
                    db.session.flush()
                    stock_changes.append({
                        'type': 'create', 
                        'id': new_stock.id,
                        'product_id': product_id,
                        'change': amount
                    })
                
                # Kaynak depodan düş
                src_stock.quantity -= amount
                stock_changes.append({
                    'type': 'update', 
                    'id': src_stock.id,
                    'product_id': product_id,
                    'change': -amount
                })
                
                transferred += amount
        
        # Durumu güncelle
        transfer_request.status = Status.DELIVERED
        transfer_request.updated_at = datetime.utcnow()
        db.session.commit()
        
        log_activity(
            LogActionType.TRANSFER_DELIVER,
            target_model='Request',
            target_id=transfer_request.id,
            details={
                'request_no': transfer_request.request_no,
                'stock_changes': stock_changes
            }
        )
        
        return jsonify({'success': True, 'message': 'Teslimat onaylandı ve stoklar güncellendi'})
        
    except Exception as e:
        db.session.rollback()
        print(f"Transfer deliver error: {e}")
        return jsonify({'success': False, 'message': 'Teslimat onaylama hatası'}), 500

@app.route('/api/transfer/complete', methods=['POST'])
@login_required
def api_transfer_complete():
    """Transferi tamamla"""
    if not current_user.has_permission('can_complete_transfers'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    
    try:
        data = request.get_json()
        request_id = data.get('request_id')
        
        if not request_id:
            return jsonify({'success': False, 'message': 'Talep ID gerekli'}), 400
        
        transfer_request = db.session.get(Request, request_id)
        if not transfer_request:
            return jsonify({'success': False, 'message': 'Transfer talebi bulunamadı'}), 404
        
        # Yetki kontrolü (hedef depo)
        if not can_access_warehouse(transfer_request.to_warehouse_id):
            return jsonify({'success': False, 'message': 'Hedef depoya erişim yetkiniz yok'}), 403
        
        # Durum kontrolü
        if transfer_request.status != Status.DELIVERED:
            return jsonify({'success': False, 'message': 'Sadece teslim edilmiş transferler tamamlanabilir'}), 400
        
        # Transferi tamamla
        transfer_request.status = Status.COMPLETED
        transfer_request.updated_at = datetime.utcnow()
        db.session.commit()
        
        log_activity(
            LogActionType.TRANSFER_COMPLETE,
            target_model='Request',
            target_id=transfer_request.id,
            details={'request_no': transfer_request.request_no}
        )
        
        return jsonify({'success': True, 'message': 'Transfer tamamlandı'})
        
    except Exception as e:
        db.session.rollback()
        print(f"Transfer complete error: {e}")
        return jsonify({'success': False, 'message': 'Transfer tamamlama hatası'}), 500

# --- DÜZELTİLMİŞ ROTA ---
@app.route('/api/transfer/start_with_barcode', methods=['POST'])
@login_required
def api_transfer_start_with_barcode():
    """Barkodla transfer başlat"""
    if not current_user.has_permission('can_start_transfers'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    
    try:
        # 1. Veri Alımı ve Temel Kontrol
        data = request.get_json()
        if data is None:
             # İstemcinin doğru formatta veri gönderdiğinden emin olmak için
             return jsonify({'success': False, 'message': 'İstek gövdesi boş veya geçerli JSON formatında değil.'}), 400
             
        request_id_raw = data.get('request_id')
        items = data.get('items', [])
        
        if not request_id_raw:
            return jsonify({'success': False, 'message': 'Talep ID gerekli'}), 400
        
        # KRİTİK DÜZELTME: request_id'yi integer'a çevir
        try:
            request_id = int(request_id_raw)
        except ValueError:
            return jsonify({'success': False, 'message': 'Talep ID sayı formatında olmalıdır.'}), 400

        transfer_request = db.session.get(Request, request_id)
        if not transfer_request:
            return jsonify({'success': False, 'message': 'Transfer talebi bulunamadı'}), 404
        
        # Yetki ve Durum Kontrolleri
        if not can_access_warehouse(transfer_request.from_warehouse_id):
            return jsonify({'success': False, 'message': 'Kaynak depoda işlem yapma yetkiniz yok'}), 403
        
        if transfer_request.status not in [Status.APPROVED, Status.PENDING]:
            return jsonify({'success': False, 'message': 'Sadece onaylanmış/bekleyen talepler barkodla toplanabilir'}), 400
        
        if not items:
            return jsonify({'success': False, 'message': 'Transfer edilecek ürün bulunamadı'}), 400
        
        # Stok kontrolü ve transfer işlemi
        stock_changes = []
        
        for item_data in items:
            # 2. Kalem Veri Doğrulama
            try:
                product_id = int(item_data.get('product_id'))
                transfer_quantity = int(item_data.get('transfer_quantity', 0))
            except (ValueError, TypeError):
                return jsonify({'success': False, 'message': 'Ürün ID veya Miktar alanı geçerli sayı formatında değil.'}), 400
            
            if transfer_quantity <= 0:
                continue
            
            product = db.session.get(Product, product_id)
            if not product:
                return jsonify({'success': False, 'message': f"Ürün ID {product_id} bulunamadı."}), 404

            # Stok kontrolü
            total_available = db.session.query(func.sum(Stock.quantity)).filter(
                Stock.product_id == product_id,
                Stock.warehouse_id == transfer_request.from_warehouse_id
            ).scalar() or 0
            
            if total_available < transfer_quantity:
                return jsonify({
                    'success': False,
                    'message': f"'{product.name}' için stok yetersiz (Mevcut: {total_available}, İstenen: {transfer_quantity})"
                }), 400
            
            # Stok düşümü (FIFO)
            required_quantity = transfer_quantity
            source_stocks = Stock.query.filter(
                Stock.product_id == product_id,
                Stock.warehouse_id == transfer_request.from_warehouse_id,
                Stock.quantity > 0
            ).order_by(Stock.expiry_date.asc().nullsfirst()).all()
            
            transferred = 0
            for src_stock in source_stocks:
                if transferred >= required_quantity:
                    break
                
                amount = min(required_quantity - transferred, src_stock.quantity)
                if amount <= 0:
                    continue
                
                # Stoktan Düş
                src_stock.quantity -= amount
                src_stock.updated_at = datetime.utcnow() # Güncelleme zamanı eklendi
                stock_changes.append({
                    'product_id': product_id,
                    'stock_id': src_stock.id,
                    'batch': src_stock.batch_number,
                    'change': -amount
                })
                transferred += amount
            
            # Transfer miktarını kaydet
            request_item = RequestItem.query.filter_by(
                request_id=request_id,
                product_id=product_id
            ).first()
            
            if request_item:
                request_item.transfer_quantity = transfer_quantity
            else:
                 # Talep edilen bir ürün olmasına rağmen RequestItem bulunamazsa uyarı
                print(f"UYARI: Talep {request_id} içinde Ürün ID {product_id} bulunamadı.")
        
        # Transfer durumunu güncelle
        transfer_request.status = Status.IN_TRANSFER
        transfer_request.updated_at = datetime.utcnow()
        db.session.commit()
        
        log_activity(
            LogActionType.TRANSFER_START_BARCODE,
            target_model='Request',
            target_id=transfer_request.id,
            details={
                'request_no': transfer_request.request_no,
                'scanned_items': items,
                'stock_changes': stock_changes
            }
        )
        
        return jsonify({'success': True, 'message': 'Barkodla transfer başlatıldı'})
        
    except ValueError as ve:
        db.session.rollback()
        # İstemciden gelen verinin hatalı işlenmesi durumunda
        print(f"Barcode transfer ValueError: {ve}")
        return jsonify({'success': False, 'message': f'Veri işleme hatası: {str(ve)}'}), 400
        
    except Exception as e:
        db.session.rollback()
        # Veritabanı veya sunucu tarafında beklenmedik hata
        print(f"KRİTİK HATA - Barcode transfer start: {e}")
        import traceback
        traceback.print_exc()
        # Bu, görseldeki "Sunucuyla iletişim kurulamadı" hatasını önler ve daha net mesaj verir.
        return jsonify({'success': False, 'message': 'Sunucu tarafında beklenmedik bir hata oluştu (Logları kontrol edin).'}), 500
# --- /DÜZELTİLMİŞ ROTA ---

# --- YENİ STOK GİRİŞİ LİSTELEME API'SI (Filtreleme Destekli) ---
@app.route('/api/tum-stok-girisleri')
@login_required
def api_tum_stok_girisleri():
    """
    Tüm stok giriş fişlerini filtreleyerek döndürür.
    Kullanılan filtreler: start_date, end_date, tedarikci_id.
    """
    if not current_user.has_permission('can_view_stock_entry'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    query = StokGiris.query.options(db.joinedload(StokGiris.tedarikci), db.joinedload(StokGiris.warehouse))
    user_warehouse_ids = [w.id for w in get_user_warehouses()]
    
    # Rol filtrelemesi (Admin değilse sadece erişilebilen depolar)
    if current_user.role != UserRole.ADMIN:
        query = query.filter(StokGiris.warehouse_id.in_(user_warehouse_ids))

    # --- Filtreleme Parametrelerini Al ---
    start_date_str = request.args.get('start_date')
    end_date_str = request.args.get('end_date')
    tedarikci_id = request.args.get('tedarikci_id', type=int)

    if start_date_str:
        try:
            # Başlangıç tarihi için o günün başı (UTC'ye çevrilmiş)
            start_dt_local = datetime.strptime(start_date_str, '%Y-%m-%d')
            start_dt_utc = pytz.timezone('Europe/Istanbul').localize(start_dt_local).astimezone(pytz.utc).replace(tzinfo=None)
            query = query.filter(StokGiris.tarih >= start_dt_utc)
        except ValueError:
            pass # Hatalı formatı görmezden gel

    if end_date_str:
        try:
            # Bitiş tarihi için o günün sonu (UTC'ye çevrilmiş)
            end_dt_local = datetime.strptime(end_date_str, '%Y-%m-%d') + timedelta(days=1)
            end_dt_utc = pytz.timezone('Europe/Istanbul').localize(end_dt_local).astimezone(pytz.utc).replace(tzinfo=None)
            query = query.filter(StokGiris.tarih < end_dt_utc)
        except ValueError:
            pass # Hatalı formatı görmezden gel

    if tedarikci_id:
        query = query.filter(StokGiris.tedarikci_id == tedarikci_id)

    # Verileri çek (En yeniden eskiye doğru sırala)
    girisler_list = query.order_by(desc(StokGiris.tarih)).all()

    # --- Verileri JSON formatına dönüştür ---
    data = []
    for giris in girisler_list:
        # Toplam tutarı hesapla
        total_amount_kdv_dahil = Decimal(0)
        for item in giris.items:
            alis_fiyati = item.alis_fiyati if item.alis_fiyati is not None else Decimal(0)
            kdv_orani = Decimal(item.kdv_orani) if item.kdv_orani is not None else Decimal(0)
            miktar = item.quantity * (item.kutu_icerigi or 1) if item.birim == 'Kutu' else item.quantity
            
            # KDV'li birim fiyat (KDV hariç birim maliyetin kdv'li hali)
            total_amount_kdv_dahil += miktar * alis_fiyati * (Decimal(1) + kdv_orani / Decimal(100))
        
        # Tarihleri İstanbul saatine çevir
        tarih_istanbul = convert_to_istanbul(giris.tarih)
        
        data.append({
            'id': giris.id,
            'fis_no': giris.fis_no,
            'is_faturali': giris.is_faturali,
            'tedarikci_adi': giris.tedarikci.firma_adi if giris.tedarikci else '-',
            'depo_adi': giris.warehouse.name if giris.warehouse else '-',
            'tarih': tarih_istanbul.isoformat(),
            'fatura_tarihi': giris.fatura_tarihi.strftime('%Y-%m-%d') if giris.fatura_tarihi else None,
            'total_amount_kdv_dahil': float(total_amount_kdv_dahil), # JS için float
        })

    return jsonify({'success': True, 'data': data})


# --- YENİ STOK GİRİŞİ DETAY API'SI ---
@app.route('/api/stok-giris-detay/<int:giris_id>')
@login_required
def api_stok_giris_detay(giris_id):
    """Belirli bir stok giriş fişinin detaylarını döndürür."""
    
    giris = StokGiris.query.options(db.joinedload(StokGiris.tedarikci), db.joinedload(StokGiris.warehouse)).get_or_404(giris_id)

    if not current_user.has_permission('can_view_stock_entry') or not can_access_warehouse(giris.warehouse_id):
        return jsonify({'success': False, 'message': 'Fiş detaylarını görme yetkiniz yok'}), 403

    # Kalem detaylarını hazırla
    items_data = []
    for item in giris.items:
        # Yeni ürün olup olmadığını kontrol etmek için Product modeline erişim gerekir
        product = db.session.get(Product, item.product_id)
        
        items_data.append({
            'product_id': item.product_id,
            'product_name': product.name if product else 'Bilinmiyor',
            # Birim, Kutu İçeriği, Fiyatlar ve SKT
            'quantity': item.quantity,
            'unit': item.birim,
            'kutu_icerigi': item.kutu_icerigi,
            'alis_fiyati': float(item.alis_fiyati) if item.alis_fiyati is not None else 0.0,
            'kdv_orani': item.kdv_orani,
            'batch_number': item.batch_number,
            'expiry_date': item.expiry_date.strftime('%Y-%m-%d') if item.expiry_date else None,
            'is_new': (item.product_id in [p.id for p in Product.query.filter(Product.created_at >= giris.tarih - timedelta(minutes=1)).all()]), # Kabaca yeni ürün kontrolü
        })

    # Fatura dosya yolunu kontrol et ve indirme URL'ini oluştur
    download_url = None
    if giris.invoice_file_path:
        # Fatura indirme rotası 'download_invoice_file' olarak varsayılır
        download_url = url_for('download_invoice_file', filename=os.path.basename(giris.invoice_file_path)) 
        
    tarih_istanbul = convert_to_istanbul(giris.tarih)

    return jsonify({
        'success': True,
        'fis_no': giris.fis_no,
        'is_faturali': giris.is_faturali,
        'fatura_tarihi': giris.fatura_tarihi.strftime('%Y-%m-%d') if giris.fatura_tarihi else None,
        'created_at': tarih_istanbul.isoformat(),
        'aciklama': giris.aciklama,
        'tedarikci_adi': giris.tedarikci.firma_adi if giris.tedarikci else '-',
        'depo_adi': giris.warehouse.name if giris.warehouse else '-',
        'invoice_file_path': giris.invoice_file_path,
        'download_url': download_url,
        'items': items_data
    })


# --- YENİ: FATURA DOSYASI İNDİRME ROTASI ---
@app.route('/uploads/invoices/<filename>')
@login_required
def download_invoice_file(filename):
    """Yüklenmiş fatura dosyalarını indirir/görüntüler."""
    
    # Güvenlik: Yüklenmiş dosyaların yolu
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)

    # Güvenlik: Dosyanın gerçekten UPLOAD_FOLDER içinde olup olmadığını kontrol et
    if not os.path.exists(file_path) or not file_path.startswith(app.config['UPLOAD_FOLDER']):
        flash('Dosya bulunamadı veya erişim engellendi.', 'danger')
        return redirect(url_for('stok_girisi')) 
        
    # Content-Disposition başlığı ile tarayıcıda doğrudan açılmasını sağlar
    return send_file(file_path, as_attachment=False)
    
@app.route('/api/request-items')
@login_required
def api_request_items():
    """Belirli bir talebe ait ürün kalemlerini döndürür."""
    request_id = request.args.get('request_id', type=int)
    
    # DÜZELTME: Eager Loading hatasını gidermek için db.session.get kullanıldı.
    req = db.session.get(Request, request_id)
    
    if not req:
        return jsonify({'success': False, 'message': 'Talep bulunamadı'}), 404
    
    # Yetki kontrolü
    is_admin = current_user.role == UserRole.ADMIN
    has_access = is_admin or can_access_warehouse(req.from_warehouse_id) or can_access_warehouse(req.to_warehouse_id)
    
    if not current_user.has_permission('can_view_requests') or not has_access: 
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    
    # JSON verisini hazırla
    items_list = []
    
    # items ilişkisi artık lazy yükleme ile çekilecek.
    for i in req.items:
        # Düzgün isim çekildiğinden emin olmak için i.product kontrolü yapıldı
        product_name = i.product.name if i.product else 'Bilinmiyor'
        product_unit = i.product.unit if i.product else ''
        product_barcode = i.product.barcode if i.product else ''

        items_list.append({
            'id': i.id, 
            'product_id': i.product_id, 
            'product_name': product_name,
            'barcode': product_barcode,
            'quantity': i.quantity, 
            'unit': product_unit
        })

    return jsonify({'success': True, 'items': items_list})
    
@app.route('/api/stock-details/<int:product_id>/<int:warehouse_id>')
@login_required
def get_stock_details(product_id, warehouse_id):
    if not current_user.has_permission('can_view_stocks') or not can_access_warehouse(warehouse_id): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    stocks = Stock.query.filter_by(product_id=product_id, warehouse_id=warehouse_id).filter(Stock.quantity > 0).order_by(Stock.expiry_date.asc().nullsfirst()).all()
    # BURADA DÜZELTİLDİ: Listeyi kapatan ']' ve sözlüğü kapatan '}' eksikti.
    return jsonify({'success': True, 'stocks': [{'id': s.id, 'batch_number': s.batch_number or 'Yok', 'expiry_date': s.expiry_date.strftime('%d.%m.%Y') if s.expiry_date else 'Yok', 'quantity': s.quantity, 'days_until_expiry': (s.expiry_date - date.today()).days if s.expiry_date else None, 'status': s.expiry_status} for s in stocks]})
@app.route('/get_consumption_items')
@login_required
def get_consumption_items():
    consumption_id = request.args.get('consumption_id'); consumption = Consumption.query.get(consumption_id)
    if not consumption or not current_user.has_permission('can_view_consumptions') or not can_access_warehouse(consumption.warehouse_id): return jsonify({'success': False, 'message': 'Fiş bulunamadı veya yetkiniz yok'}), 403
    items_with_products = db.session.query(ConsumptionItem, Product).join(Product, ConsumptionItem.product_id == Product.id).filter(ConsumptionItem.consumption_id == consumption_id).all()
    
    # DÜZELTME: Sonunda eksik olan '}' eklendi.
    return jsonify({'success': True, 'items': [{'product_name': product.name, 'barcode': product.barcode, 'quantity': item.quantity, 'unit': product.unit, 'batch_number': item.batch_number or '-'} for item, product in items_with_products]})

@app.route('/get_product_by_barcode')
@login_required
def get_product_by_barcode():
    barcode, warehouse_id = request.args.get('barcode'), request.args.get('warehouse_id', type=int)
    if not barcode or not warehouse_id: return jsonify({'success': False, 'message': 'Barkod ve Depo ID gerekli'}), 400
    if not can_access_warehouse(warehouse_id): return jsonify({'success': False, 'message': 'Bu depoya erişim yetkiniz yok'}), 403
    product = Product.query.filter_by(barcode=barcode, is_active=True).first()
    if not product: return jsonify({'success': False, 'message': 'Ürün bulunamadı veya pasif'}), 404
    total_stock = db.session.query(func.sum(Stock.quantity)).filter(Stock.product_id == product.id, Stock.warehouse_id == warehouse_id).scalar() or 0
    
    # DÜZELTME: Kodda zaten doğruydu, sadece parantez eşleşmesini sağlamak için korundu.
    return jsonify({'success': True, 'product': {'id': product.id, 'name': product.name, 'barcode': product.barcode, 'unit': product.unit}, 'stock_quantity': total_stock})

@app.route('/api/tedarikciler')
@login_required
def api_tedarikciler():
    if not current_user.has_permission('can_view_suppliers'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    tedarikciler = Tedarikci.query.filter_by(is_active=True).all()
    
    # DÜZELTME: Sonunda eksik olan '}' eklendi.
    return jsonify({'success': True, 'tedarikciler': [{'id': t.id, 'firma_adi': t.firma_adi} for t in tedarikciler]})

@app.route('/api/cariler')
@login_required
def api_cariler():
    if not current_user.has_permission('can_view_cariler'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    cariler = CariKart.query.filter_by(is_active=True).order_by(CariKart.ad_soyad).all()
    
    # DÜZELTME: Sonunda eksik olan '}' eklendi.
    return jsonify({'success': True, 'cariler': [{'id': c.id, 'ad_soyad': c.ad_soyad, 'tip': c.tip.value} for c in cariler]})

@app.route('/api/products')
@login_required
def get_products_api():
    products = Product.query.filter_by(is_active=True).order_by(Product.name).all()
    
    # DÜZELTME: Sonunda eksik olan '}' eklendi.
    return jsonify({'success': True, 'products': [{'id': p.id, 'name': p.name, 'barcode': p.barcode, 'unit': p.unit} for p in products]})

@app.route('/api/warehouses')
@login_required
def get_warehouses_api():
    warehouses = get_user_warehouses()
    
    # DÜZELTME: Sonunda eksik olan '}' eklendi.
    return jsonify({'success': True, 'warehouses': [{'id': w.id, 'name': w.name} for w in warehouses]})

@app.route('/api/branch-warehouses')
@login_required
def get_branch_warehouses():
    branch_id = request.args.get('branch_id', type=int)
    if not branch_id: return jsonify({'success': False, 'message': 'Şube ID gerekli'}), 400

    warehouses = Warehouse.query.filter_by(branch_id=branch_id, is_active=True).all()

    # DÜZELTME: Listenin ve sözlüğün doğru şekilde kapatılması sağlandı.
    return jsonify({'success': True, 'warehouses': [
        {
            'id': w.id,
            'name': w.name,
            'code': w.code,
            'type': w.warehouse_type.value,
            'is_active': w.is_active
        } for w in warehouses
    ]})

@app.route('/api/clinic-warehouses/<int:branch_id>')
@login_required
def get_clinic_warehouses(branch_id):
    """Belirli bir şubeye ait sadece Klinik/Alt Depoları döndürür."""
    if not current_user.has_permission('can_add_users') and not current_user.has_permission('can_edit_users'):
        return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403

    warehouses = Warehouse.query.filter(
        Warehouse.branch_id == branch_id,
        Warehouse.warehouse_type == WarehouseType.CLINIC,
        Warehouse.is_active == True
    ).order_by(Warehouse.name).all()

    # DÜZELTME: Listenin ve sözlüğün doğru şekilde kapatılması sağlandı.
    return jsonify({'success': True, 'warehouses': [
        {
            'id': w.id,
            'name': w.name,
            'code': w.code,
            'branch_id': w.branch_id
        } for w in warehouses
    ]})

@app.route('/api/main-warehouses')
@login_required
def get_main_warehouses():
    if not current_user.has_permission('can_add_requests'): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    warehouses = Warehouse.query.filter_by(warehouse_type=WarehouseType.CENTRAL_MAIN, is_active=True).all()
    
    # DÜZELTME: Sonunda eksik olan '}' eklendi.
    return jsonify({'success': True, 'warehouses': [{'id': w.id, 'name': w.name} for w in warehouses]})
    
# --- PDF ve Barkod Rotaları ---

@app.route('/barcode/preview/<barcode_number>')
@login_required
def barcode_preview(barcode_number):
    # Bu fonksiyon önceki kodda mevcuttu, değişiklik yok.
    if not BARCODE_AVAILABLE: return "Barkod kütüphanesi kurulu değil", 500
    try:
        ean = barcode.get_barcode_class('ean13'); img = ean(barcode_number, writer=ImageWriter()); buffer = io.BytesIO()
        img.write(buffer, {'module_height': 15.0, 'font_size': 10, 'text_distance': 5.0, 'write_text': True, 'background': 'white', 'foreground': 'black', 'center_text': True})
        buffer.seek(0); return send_file(buffer, mimetype='image/png', as_attachment=False)
    except Exception as e: return f"Barkod oluşturma hatası: {str(e)}", 500

@app.route('/reports')
@login_required
def reports():
    # Bu fonksiyon önceki kodda mevcuttu, değişiklik yok.
    if not current_user.has_permission('can_view_reports'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('reports'))
    # --- YENİ --- Hızlı istatistikleri çek (Örnek)
    stats = {
        'total_products': Product.query.filter_by(is_active=True).count(),
        'critical_stocks': Stock.query.join(Product).filter(Stock.quantity <= Product.critical_stock, Product.is_active==True, Stock.quantity > 0).count(),
        # DÜZELTME: Saat diliminden bağımsız bir başlangıç tarihi hesaplamak için UTC yerine Yerel (İstanbul) saati kullanıldı.
        'this_month_requests': Request.query.filter(Request.created_at >= convert_to_istanbul(datetime.utcnow()).replace(day=1, hour=0, minute=0, second=0, microsecond=0).astimezone(pytz.utc).replace(tzinfo=None)).count(),
        'this_month_consumptions': Consumption.query.filter(Consumption.created_at >= convert_to_istanbul(datetime.utcnow()).replace(day=1, hour=0, minute=0, second=0, microsecond=0).astimezone(pytz.utc).replace(tzinfo=None)).count(),
    }
    return render_template('reports.html', stats=stats)

# --- DÜZELTİLMİŞ RAPOR FONKSİYONLARI ---

@app.route('/reports/products')
@login_required
def report_products():
    if not current_user.has_permission('can_view_reports'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('reports'))
    products_list = Product.query.order_by(Product.name).all()
    buffer = io.BytesIO(); p = canvas.Canvas(buffer, pagesize=A4); width, height = A4; margin = 40
    title_pdf = "ÜRÜN LİSTESİ RAPORU"; subtitle = "Tüm aktif ve pasif ürünler" # PDF Başlıkları
    y = draw_pdf_page_header(p, title_pdf, subtitle) # İlk sayfa başlığı

    # Tablo başlığı fonksiyonu (tekrarı önlemek için)
    def draw_table_header(canvas, current_y):
        canvas.setFillColorRGB(*SECONDARY_COLOR); canvas.rect(margin, current_y - 20, width - 2*margin, 15, fill=1); canvas.setFillColorRGB(1, 1, 1)
        safe_draw_string(canvas, margin + 5, current_y - 15, "BARKOD", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 120, current_y - 15, "ÜRÜN ADI", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 340, current_y - 15, "BİRİM", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 400, current_y - 15, "KRİTİK", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 460, current_y - 15, "MAX", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 510, current_y - 15, "DURUM", font_name="Default-Bold", size=8)
        return current_y - 35 # Yeni y koordinatı

    y = draw_table_header(p, y) # İlk tablo başlığı

    for i, product in enumerate(products_list):
        if y < margin + 40: # Sayfa sonuna yaklaşıldıysa
            p.showPage()
            y = draw_pdf_page_header(p, title_pdf, subtitle) # --- Sonraki sayfa başlığı
            y = draw_table_header(p, y) # --- Tablo başlığını tekrar çiz

        # Satır içeriği çizimi
        p.setFillColorRGB(*ACCENT_COLOR if i % 2 == 0 else (1,1,1)); p.rect(margin, y - 5, width - 2*margin, 15, fill=1, stroke=0); p.setFillColorRGB(*TEXT_COLOR)
        safe_draw_string(p, margin + 5, y, product.barcode, size=8); safe_draw_string(p, margin + 120, y, product.name[:35], size=8); safe_draw_string(p, margin + 340, y, product.unit, size=8)
        safe_draw_string(p, margin + 400, y, str(product.critical_stock), size=8); safe_draw_string(p, margin + 460, y, str(product.max_stock), size=8); safe_draw_string(p, margin + 510, y, "Aktif" if product.is_active else "Pasif", size=8)
        y -= 18

    draw_pdf_footer(p); p.save(); buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name='urun_listesi_raporu.pdf', mimetype='application/pdf')

@app.route('/reports/critical-stocks')
@login_required
def report_critical_stocks():
    if not current_user.has_permission('can_view_reports'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('reports'))
    subtitle, critical_stocks = "", [] # Subtitle için 'title' değişkenini kullanacağız
    if current_user.role in [UserRole.ADMIN, UserRole.ANA_DEPO]:
        critical_stocks = Stock.query.join(Product).filter(Stock.quantity <= Product.critical_stock, Product.is_active==True, Stock.quantity > 0).join(Warehouse).filter(Warehouse.is_active==True).order_by(Warehouse.name, Product.name).all()
        subtitle = "TÜM AKTİF DEPOLAR"
    else:
        user_ids = [w.id for w in get_user_warehouses()]
        if user_ids: critical_stocks = Stock.query.join(Product).filter(Stock.warehouse_id.in_(user_ids), Stock.quantity <= Product.critical_stock, Product.is_active==True, Stock.quantity > 0).join(Warehouse).order_by(Warehouse.name, Product.name).all()
        subtitle = f"{current_user.branch.name if current_user.branch else ''}"
    buffer = io.BytesIO(); p = canvas.Canvas(buffer, pagesize=A4); width, height = A4; margin = 40
    title_pdf = "KRİTİK STOK RAPORU"
    y = draw_pdf_page_header(p, title_pdf, subtitle) # İlk başlık

    # Tablo başlığı fonksiyonu
    def draw_table_header(canvas, current_y):
        canvas.setFillColorRGB(*SECONDARY_COLOR); canvas.rect(margin, current_y - 20, width - 2*margin, 15, fill=1); canvas.setFillColorRGB(1, 1, 1)
        safe_draw_string(canvas, margin + 5, current_y - 15, "DEPO", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 120, current_y - 15, "ÜRÜN ADI", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 340, current_y - 15, "MEVCUT", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 400, current_y - 15, "KRİTİK", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 460, current_y - 15, "FARK", font_name="Default-Bold", size=8)
        return current_y - 35

    y = draw_table_header(p, y) # İlk tablo başlığı

    for i, stock in enumerate(critical_stocks):
        if y < margin + 40:
            p.showPage()
            y = draw_pdf_page_header(p, title_pdf, subtitle) # Sonraki başlık
            y = draw_table_header(p, y) # Tablo başlığını tekrar çiz

        p.setFillColorRGB(*ACCENT_COLOR if i % 2 == 0 else (1,1,1)); p.rect(margin, y - 5, width - 2*margin, 15, fill=1, stroke=0); p.setFillColorRGB(*TEXT_COLOR)
        safe_draw_string(p, margin + 5, y, stock.warehouse.name[:15], size=8); safe_draw_string(p, margin + 120, y, stock.product.name[:30], size=8); safe_draw_string(p, margin + 340, y, str(stock.quantity), size=8); safe_draw_string(p, margin + 400, y, str(stock.product.critical_stock), size=8)
        diff = stock.quantity - stock.product.critical_stock; p.setFillColorRGB(0.8, 0.2, 0.2) if diff < 0 else p.setFillColorRGB(*TEXT_COLOR); safe_draw_string(p, margin + 460, y, str(diff), size=8)
        y -= 18

    draw_pdf_footer(p); p.save(); buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name='kritik_stok_raporu.pdf', mimetype='application/pdf')

@app.route('/reports/requests')
@login_required
def report_requests():
    if not current_user.has_permission('can_view_reports'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('reports'))
    # DÜZELTME: start_date için UTC değil, İstanbul saatinden 30 gün öncesinin UTC karşılığı hesaplandı.
    local_start_date = convert_to_istanbul(datetime.utcnow()) - timedelta(days=30)
    utc_start_date = local_start_date.astimezone(pytz.utc).replace(tzinfo=None) # DB'de UTC olduğu için
    
    subtitle = ""; requests_list = []
    query = Request.query.filter(Request.created_at >= utc_start_date)
    
    if current_user.role != UserRole.ADMIN:
        user_ids = [w.id for w in get_user_warehouses()]; query = query.filter(or_(Request.from_warehouse_id.in_(user_ids), Request.to_warehouse_id.in_(user_ids)))
        subtitle = f"{current_user.branch.name if current_user.branch else ''} - SON 30 GÜN"
    else: subtitle = "SON 30 GÜN"
    requests_list = query.order_by(Request.created_at.desc()).all()
    buffer = io.BytesIO(); p = canvas.Canvas(buffer, pagesize=A4); width, height = A4; margin = 40
    title_pdf = "TALEP RAPORU"
    y = draw_pdf_page_header(p, title_pdf, subtitle);

    # Tablo başlığı fonksiyonu
    def draw_table_header(canvas, current_y):
        canvas.setFillColorRGB(*SECONDARY_COLOR); canvas.rect(margin, current_y - 20, width - 2*margin, 15, fill=1); canvas.setFillColorRGB(1, 1, 1)
        safe_draw_string(canvas, margin + 5, current_y - 15, "TALEP NO", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 120, current_y - 15, "TARİH", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 190, current_y - 15, "KAYNAK", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 290, current_y - 15, "HEDEF", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 390, current_y - 15, "DURUM", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 480, current_y - 15, "ÜRÜN SAY.", font_name="Default-Bold", size=8)
        return current_y - 35

    y = draw_table_header(p, y) # İlk tablo başlığı

    for i, req in enumerate(requests_list):
        if y < margin + 40:
            p.showPage()
            y = draw_pdf_page_header(p, title_pdf, subtitle)
            y = draw_table_header(p, y)

        local_created_at = convert_to_istanbul(req.created_at)
        
        p.setFillColorRGB(*ACCENT_COLOR if i % 2 == 0 else (1,1,1)); p.rect(margin, y - 5, width - 2*margin, 15, fill=1, stroke=0); p.setFillColorRGB(*TEXT_COLOR)
        safe_draw_string(p, margin + 5, y, req.request_no, size=8); 
        # DÜZELTME: İstanbul saati kullanıldı
        safe_draw_string(p, margin + 120, y, local_created_at.strftime('%d.%m.%Y %H:%M'), size=7) 
        safe_draw_string(p, margin + 190, y, req.from_warehouse.name[:12], size=8); safe_draw_string(p, margin + 290, y, req.to_warehouse.name[:12], size=8)
        safe_draw_string(p, margin + 390, y, req.status.value[:10], size=8); safe_draw_string(p, margin + 480, y, str(req.items.count()), size=8) # lazy='dynamic' .count() kullanır
        y -= 18

    draw_pdf_footer(p); p.save(); buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name='talep_raporu.pdf', mimetype='application/pdf')

@app.route('/reports/consumptions')
@login_required
def report_consumptions():
    if not current_user.has_permission('can_view_reports'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('reports'))
    
    # DÜZELTME: start_date için UTC değil, İstanbul saatinden 30 gün öncesinin UTC karşılığı hesaplandı.
    local_start_date = convert_to_istanbul(datetime.utcnow()) - timedelta(days=30)
    utc_start_date = local_start_date.astimezone(pytz.utc).replace(tzinfo=None)
    
    subtitle = ""; consumptions_list = []
    query = Consumption.query.filter(Consumption.created_at >= utc_start_date)
    
    if current_user.role != UserRole.ADMIN:
        user_ids = [w.id for w in get_user_warehouses()]; query = query.filter(Consumption.warehouse_id.in_(user_ids))
        subtitle = f"{current_user.branch.name if current_user.branch else ''} - SON 30 GÜN"
    else: subtitle = "SON 30 GÜN"
    consumptions_list = query.order_by(Consumption.created_at.desc()).all()
    buffer = io.BytesIO(); p = canvas.Canvas(buffer, pagesize=A4); width, height = A4; margin = 40
    title_pdf = "TÜKETİM RAPORU"
    y = draw_pdf_page_header(p, title_pdf, subtitle)

    # Tablo başlığı fonksiyonu
    def draw_table_header(canvas, current_y):
        canvas.setFillColorRGB(*SECONDARY_COLOR); canvas.rect(margin, current_y - 20, width - 2*margin, 15, fill=1); canvas.setFillColorRGB(1, 1, 1)
        safe_draw_string(canvas, margin + 5, current_y - 15, "FİŞ NO", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 120, current_y - 15, "TARİH", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 190, current_y - 15, "DEPO", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 290, current_y - 15, "CARİ", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 420, current_y - 15, "ÜRÜN SAY.", font_name="Default-Bold", size=8)
        safe_draw_string(canvas, margin + 480, current_y - 15, "TOP. MİK.", font_name="Default-Bold", size=8)
        return current_y - 35

    y = draw_table_header(p, y) # İlk tablo başlığı

    for i, cons in enumerate(consumptions_list):
        if y < margin + 40:
            p.showPage()
            y = draw_pdf_page_header(p, title_pdf, subtitle)
            y = draw_table_header(p, y)

        local_created_at = convert_to_istanbul(cons.created_at)
        
        p.setFillColorRGB(*ACCENT_COLOR if i % 2 == 0 else (1,1,1)); p.rect(margin, y - 5, width - 2*margin, 15, fill=1, stroke=0); p.setFillColorRGB(*TEXT_COLOR)
        safe_draw_string(p, margin + 5, y, cons.consumption_no, size=8); 
        # DÜZELTME: İstanbul saati kullanıldı
        safe_draw_string(p, margin + 120, y, local_created_at.strftime('%d.%m.%Y %H:%M'), size=7) 
        safe_draw_string(p, margin + 190, y, cons.warehouse.name[:12], size=8)
        cari_info = f"{cons.cari.ad_soyad[:15]} ({cons.cari.tip.value})" if cons.cari else "-"; safe_draw_string(p, margin + 290, y, cari_info, size=8)
        safe_draw_string(p, margin + 420, y, str(cons.items.count()), size=8); total_qty = sum(item.quantity for item in cons.items); safe_draw_string(p, margin + 480, y, str(total_qty), size=8)
        y -= 18

    draw_pdf_footer(p); p.save(); buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name='tuketim_raporu.pdf', mimetype='application/pdf')

@app.route('/reports/stock-status')
@login_required
def report_stock_status():
    if not current_user.has_permission('can_view_reports'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('reports'))
    subtitle, warehouses = "", []
    if current_user.role in [UserRole.ADMIN, UserRole.ANA_DEPO]: warehouses = Warehouse.query.filter_by(is_active=True).order_by(Warehouse.name).all(); subtitle = "TÜM DEPOLAR"
    else: warehouses = get_user_warehouses(); subtitle = f"{current_user.branch.name if current_user.branch else ''}"
    buffer = io.BytesIO(); p = canvas.Canvas(buffer, pagesize=A4); width, height = A4; margin = 40
    title_pdf = "STOK DURUMU RAPORU"
    y = draw_pdf_page_header(p, title_pdf, subtitle); # İlk başlık, y'yi ayarlar ama burada hemen kullanmayacağız

    # Depo başlığı ve tablo başlığı fonksiyonu
    def draw_warehouse_and_table_header(canvas, current_y, warehouse_name):
        # Depo Başlığı
        canvas.setFillColorRGB(*SECONDARY_COLOR); canvas.rect(margin, current_y - 20, width - 2*margin, 15, fill=1); canvas.setFillColorRGB(1, 1, 1)
        safe_draw_string(canvas, margin + 5, current_y - 15, f"DEPO: {warehouse_name}", font_name="Default-Bold", size=10)
        current_y -= 35
        # Tablo Başlığı
        canvas.setFillColorRGB(*LIGHT_COLOR); canvas.rect(margin, current_y - 20, width - 2*margin, 15, fill=1); canvas.setFillColorRGB(*TEXT_COLOR); canvas.setFont(get_available_font(bold=True), 8)
        safe_draw_string(canvas, margin + 5, current_y - 15, "ÜRÜN ADI")
        safe_draw_string(canvas, margin + 200, current_y - 15, "BARKOD")
        safe_draw_string(canvas, margin + 300, current_y - 15, "MİKTAR")
        safe_draw_string(canvas, margin + 360, current_y - 15, "KRİTİK")
        safe_draw_string(canvas, margin + 420, current_y - 15, "PARTİ")
        safe_draw_string(canvas, margin + 480, current_y - 15, "SKT")
        return current_y - 35

    y = height - 100 # Başlangıç y'si, depo başlığından önce
    for warehouse in warehouses:
        # Sayfa sonu kontrolü (depo başlığı için yeterli alan var mı?)
        if y < margin + 100:
            p.showPage()
            y = draw_pdf_page_header(p, title_pdf, subtitle) # Yeni sayfa başlığı
            y = height - 100 # Y'yi sıfırla

        y = draw_warehouse_and_table_header(p, y, warehouse.name) # Depo ve tablo başlığını çiz

        stocks = Stock.query.filter(Stock.warehouse_id == warehouse.id, Stock.quantity > 0).join(Product).filter(Product.is_active==True).order_by(Product.name, Stock.expiry_date.asc().nullsfirst()).all()
        if not stocks:
            safe_draw_string(p, margin + 5, y, "Stok bulunmamaktadır.", size=8)
            y -= 20 # Boşluk bırak
        else:
            for i, stock in enumerate(stocks):
                # Sayfa sonu kontrolü (satır için)
                if y < margin + 40:
                    p.showPage()
                    y = draw_pdf_page_header(p, title_pdf, subtitle) # Yeni sayfa başlığı
                    y = draw_warehouse_and_table_header(p, y, warehouse.name) # Başlıkları tekrar çiz

                p.setFillColorRGB(*ACCENT_COLOR if i % 2 == 0 else (1,1,1)); p.rect(margin, y - 5, width - 2*margin, 15, fill=1, stroke=0); p.setFillColorRGB(*TEXT_COLOR)
                safe_draw_string(p, margin + 5, y, stock.product.name[:28], size=8); safe_draw_string(p, margin + 200, y, stock.product.barcode, size=8); safe_draw_string(p, margin + 300, y, str(stock.quantity), size=8); safe_draw_string(p, margin + 360, y, str(stock.product.critical_stock), size=8); safe_draw_string(p, margin + 420, y, stock.batch_number or '-', size=8); safe_draw_string(p, margin + 480, y, stock.expiry_date.strftime('%d.%m.%Y') if stock.expiry_date else '-', size=8)
                y -= 18
            y -= 20 # Depolar arası boşluk

    draw_pdf_footer(p); p.save(); buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name='stok_durumu_raporu.pdf', mimetype='application/pdf')


@app.route('/reports/movements')
@login_required
def report_movements():
    if not current_user.has_permission('can_view_reports'): flash('Yetkiniz yok.', 'danger'); return redirect(url_for('reports'))
    
    # DÜZELTME: start_date için UTC değil, İstanbul saatinden 30 gün öncesinin UTC karşılığı hesaplandı.
    local_start_date = convert_to_istanbul(datetime.utcnow()) - timedelta(days=30)
    utc_start_date = local_start_date.astimezone(pytz.utc).replace(tzinfo=None)
    
    movements = []
    user_ids = [w.id for w in get_user_warehouses()]
    
    req_q = Request.query.filter(Request.updated_at >= utc_start_date, Request.status == Status.COMPLETED).options(db.joinedload(Request.items).joinedload(RequestItem.product))
    cons_q = Consumption.query.filter(Consumption.created_at >= utc_start_date).options(db.joinedload(Consumption.items).joinedload(ConsumptionItem.product))
    giris_q = StokGiris.query.filter(StokGiris.tarih >= utc_start_date).options(db.joinedload(StokGiris.items).joinedload(StokGirisItem.product))
    
    if current_user.role != UserRole.ADMIN:
        req_q = req_q.filter(or_(Request.from_warehouse_id.in_(user_ids), Request.to_warehouse_id.in_(user_ids)))
        cons_q = cons_q.filter(Consumption.warehouse_id.in_(user_ids))
        giris_q = giris_q.filter(StokGiris.warehouse_id.in_(user_ids))
        
    # --- Veri toplama list comprehension olarak düzeltildi ---
    movements.extend([{'date': req.updated_at, 'type': 'TRANSFER', 'product': i.product.name, 'qty': i.quantity, 'from': req.from_warehouse.name, 'to': req.to_warehouse.name, 'ref': req.request_no} for req in req_q.all() for i in req.items])
    movements.extend([{'date': cons.created_at, 'type': 'TÜKETİM', 'product': i.product.name, 'qty': i.quantity, 'from': cons.warehouse.name, 'to': cons.cari.ad_soyad if cons.cari else '-', 'ref': cons.consumption_no} for cons in cons_q.all() for i in cons.items])
    movements.extend([{'date': giris.tarih, 'type': 'GİRİŞ', 'product': i.product.name, 'qty': i.quantity, 'from': giris.tedarikci.firma_adi, 'to': giris.warehouse.name, 'ref': giris.fis_no} for giris in giris_q.all() for i in giris.items])

    movements.sort(key=lambda x: x['date'], reverse=True)
    subtitle = f"SON 30 GÜN ({current_user.branch.name if current_user.role == UserRole.BRANCH else 'TÜMÜ'})"
    buffer = io.BytesIO(); p = canvas.Canvas(buffer, pagesize=A4); width, height = A4; margin = 40
    title_pdf = "STOK HAREKET RAPORU"
    y = draw_pdf_page_header(p, title_pdf, subtitle)

    # Tablo başlığı fonksiyonu
    def draw_table_header(canvas, current_y):
        canvas.setFillColorRGB(*SECONDARY_COLOR); canvas.rect(margin, current_y - 20, width - 2*margin, 15, fill=1); canvas.setFillColorRGB(1, 1, 1); canvas.setFont(get_available_font(bold=True), 7)
        safe_draw_string(canvas, margin + 5, current_y - 15, "TARİH")
        safe_draw_string(canvas, margin + 65, current_y - 15, "TÜR")
        safe_draw_string(canvas, margin + 110, current_y - 15, "ÜRÜN")
        safe_draw_string(canvas, margin + 260, current_y - 15, "MİK.")
        safe_draw_string(canvas, margin + 295, current_y - 15, "KAYNAK/TEDARİKÇİ")
        safe_draw_string(canvas, margin + 410, current_y - 15, "HEDEF/CARİ")
        safe_draw_string(canvas, margin + 500, current_y - 15, "REF NO")
        return current_y - 35

    y = draw_table_header(p, y) # İlk tablo başlığı

    for i, move in enumerate(movements):
        if y < margin + 40:
            p.showPage()
            y = draw_pdf_page_header(p, title_pdf, subtitle)
            y = draw_table_header(p, y)

        local_date = convert_to_istanbul(move['date'])
        
        p.setFillColorRGB(*ACCENT_COLOR if i % 2 == 0 else (1,1,1)); p.rect(margin, y - 5, width - 2*margin, 15, fill=1, stroke=0); p.setFillColorRGB(*TEXT_COLOR)
        # DÜZELTME: İstanbul saati kullanıldı
        safe_draw_string(p, margin + 5, y, local_date.strftime('%d.%m.%y %H:%M'), size=7)
        safe_draw_string(p, margin + 65, y, move['type'], size=7)
        safe_draw_string(p, margin + 110, y, move['product'][:24], size=7)
        safe_draw_string(p, margin + 260, y, str(move['qty']), size=7)
        safe_draw_string(p, margin + 295, y, move['from'][:18], size=7)
        safe_draw_string(p, margin + 410, y, move['to'][:18], size=7)
        safe_draw_string(p, margin + 500, y, move['ref'][:10], size=7)
        y -= 18

    draw_pdf_footer(p); p.save(); buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name='stok_hareket_raporu.pdf', mimetype='application/pdf')


# --- Tek Fiş PDF Rotaları ---

@app.route('/pdf/request/<int:request_id>')
@login_required
def pdf_request(request_id):
    req = Request.query.get_or_404(request_id)
    if not current_user.has_permission('can_view_requests') or (current_user.role != UserRole.ADMIN and not can_access_warehouse(req.from_warehouse_id) and not can_access_warehouse(req.to_warehouse_id)): return redirect(url_for('requests'))
    buffer=io.BytesIO(); p=canvas.Canvas(buffer, pagesize=A4); w, h = A4; m=40
    title="TALEP FİŞİ"; subtitle=f"No: {req.request_no}"
    y = draw_pdf_page_header(p, title, subtitle) # Sadece ilk başlık yeterli

    local_created_at = convert_to_istanbul(req.created_at)

    p.setFillColorRGB(*LIGHT_COLOR); p.rect(m, y - 60, w - 2*m, 60, fill=1); p.setFillColorRGB(*TEXT_COLOR)
    safe_draw_string(p, m+5, y-10, f"Gönderen: {req.from_warehouse.name}", size=9); safe_draw_string(p, m+250, y-10, f"Alıcı: {req.to_warehouse.name}", size=9)
    safe_draw_string(p, m+5, y-30, f"Durum: {req.status.value}", size=9); 
    # DÜZELTME: İstanbul saati kullanıldı
    safe_draw_string(p, m+250, y-30, f"Tarih: {local_created_at.strftime('%d.%m.%Y %H:%M')}", size=9)
    y-=80
    p.setFillColorRGB(*SECONDARY_COLOR); p.rect(m, y-20, w-2*m, 15, fill=1); p.setFillColorRGB(1,1,1)
    safe_draw_string(p, m+5, y-15, "ÜRÜN ADI", font_name="Default-Bold", size=8); safe_draw_string(p, m+220, y-15, "BARKOD", font_name="Default-Bold", size=8); safe_draw_string(p, m+360, y-15, "MİKTAR", font_name="Default-Bold", size=8); safe_draw_string(p, m+450, y-15, "BİRİM", font_name="Default-Bold", size=8);
    y-=35
    for i, item in enumerate(req.items):
        # Tek sayfaya sığacağı varsayılır, sayfa kontrolü eklenmedi. Uzun listelerde gerekebilir.
        p.setFillColorRGB(*ACCENT_COLOR if i%2==0 else (1,1,1)); p.rect(m, y-5, w-2*m, 15, fill=1, stroke=0); p.setFillColorRGB(*TEXT_COLOR)
        safe_draw_string(p, m+5, y, item.product.name[:30], size=8); safe_draw_string(p, m+220, y, item.product.barcode, size=8); safe_draw_string(p, m+360, y, str(item.quantity), size=8); safe_draw_string(p, m+450, y, item.product.unit, size=8);
        y-=18
    y=m+80; p.line(m+50,y, m+200,y); p.line(w-200,y, w-50,y); safe_draw_string(p, m+80, y-10, "Hazırlayan", size=8); safe_draw_string(p, w-150, y-10, "Onaylayan", size=8)
    draw_pdf_footer(p); p.save(); buffer.seek(0); return send_file(buffer, as_attachment=True, download_name=f'talep_{req.request_no}.pdf', mimetype='application/pdf')

@app.route('/pdf/consumption/<int:consumption_id>')
@login_required
def pdf_consumption(consumption_id):
    cons = Consumption.query.options(db.joinedload(Consumption.cari)).get_or_404(consumption_id)
    if not current_user.has_permission('can_view_consumptions') or not can_access_warehouse(cons.warehouse_id): return redirect(url_for('consumptions'))
    buffer=io.BytesIO(); p=canvas.Canvas(buffer, pagesize=A5); w, h = A5; m=30
    title="TÜKETİM FİŞİ"; subtitle=f"No: {cons.consumption_no}"
    y = draw_pdf_page_header(p, title, subtitle)
    
    local_created_at = convert_to_istanbul(cons.created_at)

    p.setFillColorRGB(*LIGHT_COLOR); p.rect(m, y - 50, w - 2*m, 50, fill=1); p.setFillColorRGB(*TEXT_COLOR)
    cari = f"{cons.cari.ad_soyad[:20]}({cons.cari.tip.value})" if cons.cari else "-"; safe_draw_string(p, m+5, y-10, f"Depo: {cons.warehouse.name[:15]}", size=8); safe_draw_string(p, m+180, y-10, f"Cari: {cari}", size=8)
    safe_draw_string(p, m+5, y-25, f"Açıklama: {cons.description[:30]}", size=8); 
    # DÜZELTME: İstanbul saati kullanıldı
    safe_draw_string(p, m+180, y-25, f"Tarih: {local_created_at.strftime('%d.%m.%y %H:%M')}", size=8)
    y-=60
    p.setFillColorRGB(*SECONDARY_COLOR); p.rect(m, y-15, w-2*m, 12, fill=1); p.setFillColorRGB(1,1,1)
    safe_draw_string(p, m+5, y-10, "ÜRÜN", font_name="Default-Bold", size=7); safe_draw_string(p, m+150, y-10, "BARKOD", font_name="Default-Bold", size=7); safe_draw_string(p, m+240, y-10, "MİK.", font_name="Default-Bold", size=7); safe_draw_string(p, m+290, y-10, "PARTİ", font_name="Default-Bold", size=7)
    y-=25
    for i, item in enumerate(cons.items):
        # A5 olduğu için taşma ihtimali daha az, sayfa kontrolü eklenmedi.
        p.setFillColorRGB(*ACCENT_COLOR if i%2==0 else (1,1,1)); p.rect(m, y-4, w-2*m, 12, fill=1, stroke=0); p.setFillColorRGB(*TEXT_COLOR)
        safe_draw_string(p, m+5, y, item.product.name[:20], size=7); safe_draw_string(p, m+150, y, item.product.barcode, size=7); safe_draw_string(p, m+240, y, str(item.quantity), size=7); safe_draw_string(p, m+290, y, item.batch_number or '-', size=7)
        y-=15
    y=m+60; p.line(m+30,y, m+150,y); safe_draw_string(p, m+50, y-10, "Teslim Eden", size=7)
    draw_pdf_footer(p); p.save(); buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name=f'tuketim_{cons.consumption_no}.pdf', mimetype='application/pdf')

@app.route('/pdf/transfer-slip/<int:request_id>')
@login_required
def pdf_transfer_slip(request_id):
    req = Request.query.get_or_404(request_id)
    if req.status not in [Status.IN_TRANSFER, Status.DELIVERED, Status.COMPLETED]: flash('Talep transfer aşamasında değil.', 'warning'); return redirect(url_for('transfers'))
    if not current_user.has_permission('can_view_transfers') or (current_user.role != UserRole.ADMIN and not can_access_warehouse(req.from_warehouse_id) and not can_access_warehouse(req.to_warehouse_id)): return redirect(url_for('transfers'))
    buffer=io.BytesIO(); p=canvas.Canvas(buffer, pagesize=A4); w, h = A4; m=40
    title="TRANSFER FİŞİ"; subtitle=f"No: {req.request_no}"
    y = draw_pdf_page_header(p, title, subtitle)

    local_updated_at = convert_to_istanbul(req.updated_at)
    
    p.setFillColorRGB(*LIGHT_COLOR); p.rect(m, y - 80, w - 2*m, 80, fill=1); p.setFillColorRGB(*TEXT_COLOR)
    safe_draw_string(p, m+5, y-10, f"Gönderen: {req.from_warehouse.name}", size=9); safe_draw_string(p, m+250, y-10, f"Alıcı: {req.to_warehouse.name}", size=9)
    safe_draw_string(p, m+5, y-30, f"Durum: {req.status.value}", size=9); 
    # DÜZELTME: İstanbul saati kullanıldı
    safe_draw_string(p, m+250, y-30, f"Transfer Trh: {local_updated_at.strftime('%d.%m.%Y %H:%M')}", size=9)
    safe_draw_string(p, m+5, y-50, f"Açıklama: {req.description or '-'}", size=9)
    y-=100
    p.setFillColorRGB(*SECONDARY_COLOR); p.rect(m, y-20, w-2*m, 15, fill=1); p.setFillColorRGB(1,1,1)
    safe_draw_string(p, m+5, y-15, "ÜRÜN ADI", font_name="Default-Bold", size=8); safe_draw_string(p, m+220, y-15, "BARKOD", font_name="Default-Bold", size=8); safe_draw_string(p, m+360, y-15, "MİKTAR", font_name="Default-Bold", size=8)
    y-=35
    for i, item in enumerate(req.items):
        # Tek sayfaya sığacağı varsayılır
        p.setFillColorRGB(*ACCENT_COLOR if i%2==0 else (1,1,1)); p.rect(m, y-5, w-2*m, 15, fill=1, stroke=0); p.setFillColorRGB(*TEXT_COLOR)
        safe_draw_string(p, m+5, y, item.product.name[:30], size=8); safe_draw_string(p, m+220, y, item.product.barcode, size=8); safe_draw_string(p, m+360, y, str(item.quantity), size=8)
        y-=18
    y=m+100; p.line(m+50,y, m+200,y); p.line(w-200,y, w-50,y); safe_draw_string(p, m+80, y-10, "Teslim Eden", size=8); safe_draw_string(p, w-150, y-10, "Teslim Alan", size=8)
    draw_pdf_footer(p); p.save(); buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name=f'transfer_{req.request_no}.pdf', mimetype='application/pdf')

@app.route('/pdf/request/preview/<int:request_id>')
@login_required
def pdf_request_preview(request_id):
    req = Request.query.get_or_404(request_id)
    if not current_user.has_permission('can_view_requests') or (current_user.role != UserRole.ADMIN and not can_access_warehouse(req.from_warehouse_id) and not can_access_warehouse(req.to_warehouse_id)): return jsonify({'success': False, 'message': 'Yetkiniz yok'}), 403
    buffer=io.BytesIO(); p=canvas.Canvas(buffer, pagesize=A4); w, h = A4; m=40
    title="TALEP ÖNİZLEME"; subtitle=f"No: {req.request_no}"
    y = draw_pdf_page_header(p, title, subtitle)

    local_created_at = convert_to_istanbul(req.created_at)
    
    p.setFillColorRGB(*LIGHT_COLOR); p.rect(m, y - 60, w - 2*m, 60, fill=1); p.setFillColorRGB(*TEXT_COLOR)
    safe_draw_string(p, m+5, y-10, f"Gönderen: {req.from_warehouse.name}", size=9); safe_draw_string(p, m+250, y-10, f"Alıcı: {req.to_warehouse.name}", size=9)
    safe_draw_string(p, m+5, y-30, f"Durum: {req.status.value}", size=9); 
    # DÜZELTME: İstanbul saati kullanıldı
    safe_draw_string(p, m+250, y-30, f"Tarih: {local_created_at.strftime('%d.%m.%Y %H:%M')}", size=9)
    y-=80
    p.setFillColorRGB(*SECONDARY_COLOR); p.rect(m, y-20, w-2*m, 15, fill=1); p.setFillColorRGB(1,1,1)
    safe_draw_string(p, m+5, y-15, "ÜRÜN ADI", font_name="Default-Bold", size=8); safe_draw_string(p, m+220, y-15, "BARKOD", font_name="Default-Bold", size=8); safe_draw_string(p, m+360, y-15, "MİKTAR", font_name="Default-Bold", size=8); safe_draw_string(p, m+450, y-15, "BİRİM", font_name="Default-Bold", size=8);
    y-=35
    for i, item in enumerate(req.items):
        # Tek sayfaya sığacağı varsayılır
        p.setFillColorRGB(*ACCENT_COLOR if i%2==0 else (1,1,1)); p.rect(m, y-5, w-2*m, 15, fill=1, stroke=0); p.setFillColorRGB(*TEXT_COLOR)
        safe_draw_string(p, m+5, y, item.product.name[:30], size=8); safe_draw_string(p, m+220, y, item.product.barcode, size=8); safe_draw_string(p, m+360, y, str(item.quantity), size=8); safe_draw_string(p, m+450, y, item.product.unit, size=8);
        y-=18
    draw_pdf_footer(p); p.save(); buffer.seek(0)
    # Preview olduğu için as_attachment=False
    return send_file(buffer, as_attachment=False, download_name=f'talep_onizleme_{req.request_no}.pdf', mimetype='application/pdf')

# --- YENİ: İşlem Kayıtları (Log) Sayfası ---
# ... (activity_logs rotası aynı kalacak)

@app.route('/activity-logs')
@login_required
def activity_logs():
    # Sadece Admin erişebilir
    if current_user.role != UserRole.ADMIN:
        flash('Bu sayfaya erişim yetkiniz yok.', 'danger')
        return redirect(url_for('dashboard'))

    # Sayfalama için sayfa numarasını al (varsayılan 1)
    page = request.args.get('page', 1, type=int)
    # Sayfa başına gösterilecek kayıt sayısı
    per_page = 25 

    # Logları veritabanından çek, en yeniden eskiye doğru sırala ve sayfalama yap
    logs_pagination = ActivityLog.query.order_by(desc(ActivityLog.timestamp))\
                                         .options(db.joinedload(ActivityLog.user))\
                                         .paginate(page=page, per_page=per_page, error_out=False)

    logs = logs_pagination.items
    total_logs = logs_pagination.total

    return render_template('activity_logs.html',
                           logs=logs,
                           pagination=logs_pagination,
                           total_logs=total_logs)

# --- /YENİ: İşlem Kayıtları (Log) Sayfası ---

# --- Uygulama Başlatma ---
if __name__ == '__main__':
    def get_local_ip():
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            s.connect(("8.8.8.8", 80))
            ip = s.getsockname()[0]
            s.close()
            return ip
        except Exception:
            return "127.0.0.1"

    with app.app_context():
        db_filename = app.config['SQLALCHEMY_DATABASE_URI'].replace('sqlite:///', '')
        db_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), db_filename)
        try:
            if not os.path.exists(db_path):
                print(f"Veritabanı dosyası ({db_filename}) bulunamadı, oluşturuluyor...")
                db.create_all()
                print("Veritabanı tabloları oluşturuldu.")
                if not User.query.first():
                    print("Başlangıç verileri ekleniyor...")
                    # Yönetici kullanıcısı
                    admin = User(username='admin', email='admin@example.com', role=UserRole.ADMIN, is_active=True)
                    admin.set_password('admin123') # MUTLAKA DEĞİŞTİRİN
                    # Yöneticiye tüm yetkileri ver
                    permission_fields = [attr for attr in dir(User) if attr.startswith('can_')]
                    for field in permission_fields:
                        setattr(admin, field, True)
                        
                    # Merkez Şube
                    merkez = Branch(name='Merkez Şube', code='MRK', is_active=True)
                    db.session.add_all([admin, merkez])
                    db.session.flush() # ID'leri almak için

                    # Merkezi Ana Depo
                    ana_depo = Warehouse(name='Merkezi Ana Depo', code='ANA', branch_id=merkez.id, warehouse_type=WarehouseType.CENTRAL_MAIN, is_active=True)
                    db.session.add(ana_depo)
                    db.session.commit()
                    print("Admin (admin/admin123 - LÜTFEN ŞİFREYİ DEĞİŞTİRİN), Merkez Şube ve Merkezi Ana Depo oluşturuldu.")
            else:
                # Veritabanı varsa, şema kontrolü
                try:
                    inspector = db.inspect(db.engine)
                    db_tables = set(inspector.get_table_names())
                    model_tables = set(db.metadata.tables.keys())
                    missing_tables = model_tables - db_tables
                    if missing_tables:
                        print(f"!!! UYARI: Veritabanında eksik tablolar olabilir: {missing_tables}. Migration kullanmayı düşünün.")
                        for table_name in missing_tables: # Eksik tabloları oluşturmayı dene
                            try:
                                if table_name in db.metadata.tables:
                                    db.metadata.tables[table_name].create(db.engine)
                                    print(f"{table_name} tablosu oluşturuldu.")
                            except Exception as create_e:
                                print(f"HATA: {table_name} tablosu oluşturulamadı: {create_e}")
                                
                    # Yeni sütunların kontrolü (Çok kapsamlı, örnek bırakıldı)
                    user_columns = [c['name'] for c in inspector.get_columns('users')] if 'users' in db_tables else []
                    required_new_user_columns = ['warehouse_id', 'can_view_purchase_requests', 'can_add_purchase_requests', 'can_approve_purchase_requests']
                    
                    if any(col not in user_columns for col in required_new_user_columns):
                        print("="*60)
                        print("!!! ÖNEMLİ UYARI: 'users' tablonuzda yeni yetki/ilişki sütunları eksik.")
                        print("ÇÖZÜM: Yeni sütunları manuel ekleyin veya 'medstock.db' dosyasını silip yeniden başlatın.")
                        print("="*60)


                except Exception as inspect_e:
                    print(f"Veritabanı şeması kontrol edilirken hata: {inspect_e}")

        except Exception as db_init_e:
            print(f"Veritabanı veya başlangıç verisi oluşturulurken HATA: {db_init_e}")
            traceback.print_exc()
            db.session.rollback()

    host_ip = get_local_ip()
    port = int(os.environ.get('PORT', 5000))
    debug_mode = os.environ.get('FLASK_DEBUG', 'True').lower() in ['true', '1', 't']

    print(f"===================================================")
    print(f" ESNAN-İTS BAŞLATILIYOR...")
    print(f" Veritabanı: {db_filename}")
    print(f" Debug Modu: {debug_mode}")
    print(f" Sunucuya şu adreslerden erişilebilir:")
    print(f"  -> Lokal: http://127.0.0.1:{port}")
    print(f"  -> Ağ:    http://{host_ip}:{port} (Eğer ağ ayarları izin veriyorsa)")
    print(f"===================================================")

    app.run(host='0.0.0.0', port=port, debug=debug_mode)