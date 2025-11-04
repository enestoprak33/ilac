# -*- coding: utf-8 -*-
from flask_sqlalchemy import SQLAlchemy
from flask_login import UserMixin
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime, date, timedelta
from enum import Enum
from decimal import Decimal
import json

db = SQLAlchemy()

# --- Enum Tanımları ---
class UserRole(Enum):
    ADMIN = 'Yönetici'
    ANA_DEPO = 'Ana Depo Sorumlusu'
    SUBE_DEPO = 'Şube Depo Sorumlusu'
    KLINIK = 'Klinik Kullanıcısı'

class WarehouseType(Enum):
    CENTRAL_MAIN = 'Merkezi Ana Depo'
    BRANCH_MAIN = 'Şube Ana Deposu'
    CLINIC = 'Klinik / Alt Depo'

class Status(Enum):
    PENDING = 'Bekliyor'
    APPROVED = 'Onaylandı - Transfer Bekliyor'
    REJECTED = 'Reddedildi'
    IN_TRANSFER = 'Transfer Ediliyor'
    DELIVERED = 'Teslim Edildi'
    COMPLETED = 'Tamamlandı'

class CariTip(Enum):
    HASTA = 'Hasta'
    PERSONEL = 'Personel'
    DIGER = 'Diğer'

class LogActionType(Enum):
    LOGIN_SUCCESS = 'Giriş Başarılı'
    LOGOUT = 'Çıkış Yapıldı'
    PRODUCT_CREATE = 'Ürün Oluşturuldu'
    PRODUCT_UPDATE = 'Ürün Güncellendi'
    PRODUCT_DEACTIVATE = 'Ürün Pasif Edildi'
    PRODUCT_DELETE = 'Ürün Silindi'
    REQUEST_CREATE = 'Talep Oluşturuldu'
    REQUEST_APPROVE = 'Talep Onaylandı'
    REQUEST_REJECT = 'Talep Reddedildi'
    REQUEST_EDIT = 'Talep Düzenlendi'
    REQUEST_DELETE = 'Talep Silindi'
    TRANSFER_START = 'Transfer Başlatıldı'
    TRANSFER_DELIVER = 'Transfer Teslim Alındı'
    TRANSFER_COMPLETE = 'Transfer Tamamlandı'
    CONSUMPTION_CREATE = 'Tüketim Yapıldı'
    CONSUMPTION_DELETE = 'Tüketim İptal Edildi'
    STOCK_ENTRY_CREATE = 'Stok Girişi Yapıldı'
    STOCK_ADJUST = 'Stok Düzeltildi'
    STOCK_DELETE_ZERO = 'Boş Stok Kaydı Silindi'
    STOCK_IMPORT = 'Stok Import Edildi'
    USER_CREATE = 'Kullanıcı Oluşturuldu'
    USER_UPDATE = 'Kullanıcı Güncellendi'
    USER_DEACTIVATE = 'Kullanıcı Pasif Edildi'
    BRANCH_CREATE = 'Şube Oluşturuldu'
    BRANCH_UPDATE = 'Şube Güncellendi'
    BRANCH_DEACTIVATE = 'Şube Pasif Edildi'
    WAREHOUSE_CREATE = 'Depo Oluşturuldu'
    WAREHOUSE_UPDATE = 'Depo Güncellendi'
    WAREHOUSE_DEACTIVATE = 'Depo Pasif Edildi'
    SUPPLIER_CREATE = 'Tedarikçi Oluşturuldu'
    SUPPLIER_UPDATE = 'Tedarikçi Güncellendi'
    SUPPLIER_DEACTIVATE = 'Tedarikçi Pasif Edildi'
    SUPPLIER_DELETE = 'Tedarikçi Silindi'
    CARI_CREATE = 'Cari Kart Oluşturuldu'
    CARI_UPDATE = 'Cari Kart Güncellendi'
    CARI_DEACTIVATE = 'Cari Kart Pasif Edildi'
    CARI_DELETE = 'Cari Kart Silindi'
    STOCK_COUNT_START = 'Sayım Başlatıldı'
    STOCK_COUNT_SAVE = 'Sayım Verisi Kaydedildi'
    STOCK_COUNT_COMPLETE = 'Sayım Tamamlandı'
    STOCK_COUNT_APPLIED = 'Sayım Farkları Uygulandı'


# --- Model Tanımları ---

class User(UserMixin, db.Model):
    __tablename__ = 'users'
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False, index=True)
    email = db.Column(db.String(120), unique=True, nullable=False, index=True)
    password_hash = db.Column(db.String(200), nullable=False)
    role = db.Column(db.Enum(UserRole), nullable=False, default=UserRole.KLINIK)
    is_active = db.Column(db.Boolean, default=True, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    # Şube Depo Sorumlusu veya Klinik Kullanıcısı için: Hangi şubeye bağlı?
    branch_id = db.Column(db.Integer, db.ForeignKey('branches.id'), nullable=True)
    branch = db.relationship('Branch', backref='users')
    
    # SADECE Klinik Kullanıcısı için: Hangi kliniğe (depoya) bağlı? 
    warehouse_id = db.Column(db.Integer, db.ForeignKey('warehouses.id'), nullable=True)
    warehouse = db.relationship('Warehouse', backref='users')

    # --- Detaylı Yetkiler ---
    can_view_users = db.Column(db.Boolean, default=False, nullable=False)
    can_add_users = db.Column(db.Boolean, default=False, nullable=False)
    can_edit_users = db.Column(db.Boolean, default=False, nullable=False)
    can_delete_users = db.Column(db.Boolean, default=False, nullable=False)
    can_view_products = db.Column(db.Boolean, default=False, nullable=False)
    can_add_products = db.Column(db.Boolean, default=False, nullable=False)
    can_edit_products = db.Column(db.Boolean, default=False, nullable=False)
    can_delete_products = db.Column(db.Boolean, default=False, nullable=False)
    can_view_stock_entry = db.Column(db.Boolean, default=False, nullable=False)
    can_add_stock_entry = db.Column(db.Boolean, default=False, nullable=False)
    can_view_suppliers = db.Column(db.Boolean, default=False, nullable=False)
    can_add_suppliers = db.Column(db.Boolean, default=False, nullable=False)
    can_edit_suppliers = db.Column(db.Boolean, default=False, nullable=False)
    can_delete_suppliers = db.Column(db.Boolean, default=False, nullable=False)
    can_view_cariler = db.Column(db.Boolean, default=False, nullable=False)
    can_add_cariler = db.Column(db.Boolean, default=False, nullable=False)
    can_edit_cariler = db.Column(db.Boolean, default=False, nullable=False)
    can_delete_cariler = db.Column(db.Boolean, default=False, nullable=False)
    can_view_requests = db.Column(db.Boolean, default=False, nullable=False)
    can_add_requests = db.Column(db.Boolean, default=False, nullable=False)
    can_edit_own_requests = db.Column(db.Boolean, default=False, nullable=False)
    can_delete_own_requests = db.Column(db.Boolean, default=False, nullable=False)
    can_approve_requests = db.Column(db.Boolean, default=False, nullable=False)
    can_view_transfers = db.Column(db.Boolean, default=False, nullable=False)
    can_start_transfers = db.Column(db.Boolean, default=False, nullable=False)
    can_confirm_delivery = db.Column(db.Boolean, default=False, nullable=False)
    can_complete_transfers = db.Column(db.Boolean, default=False, nullable=False)
    can_view_consumptions = db.Column(db.Boolean, default=False, nullable=False)
    can_add_consumptions = db.Column(db.Boolean, default=False, nullable=False)
    can_delete_consumptions = db.Column(db.Boolean, default=False, nullable=False)
    can_view_stocks = db.Column(db.Boolean, default=False, nullable=False)
    can_adjust_stocks = db.Column(db.Boolean, default=False, nullable=False)
    can_delete_zero_stocks = db.Column(db.Boolean, default=False, nullable=False)
    can_import_stocks = db.Column(db.Boolean, default=False, nullable=False)
    can_view_warehouses = db.Column(db.Boolean, default=False, nullable=False)
    can_add_warehouses = db.Column(db.Boolean, default=False, nullable=False)
    can_edit_warehouses = db.Column(db.Boolean, default=False, nullable=False)
    can_delete_warehouses = db.Column(db.Boolean, default=False, nullable=False)
    can_view_reports = db.Column(db.Boolean, default=False, nullable=False)
    # Satın alma yetkileri kaldırıldı (İSTEK ÜZERİNE)
    
    def set_password(self, password):
        self.password_hash = generate_password_hash(password)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)

    def has_permission(self, permission_name):
        if self.role == UserRole.ADMIN:
            return True
        return getattr(self, permission_name, False) is True

    def __repr__(self):
        return f'<User {self.username}>'

class Branch(db.Model):
    __tablename__ = 'branches'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    code = db.Column(db.String(20), unique=True, nullable=False, index=True)
    address = db.Column(db.Text)
    phone = db.Column(db.String(20))
    is_active = db.Column(db.Boolean, default=True, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def __repr__(self):
        return f'<Branch {self.name}>'

class Warehouse(db.Model):
    __tablename__ = 'warehouses'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    code = db.Column(db.String(20), unique=True, nullable=False, index=True)
    branch_id = db.Column(db.Integer, db.ForeignKey('branches.id'), nullable=False)
    warehouse_type = db.Column(db.Enum(WarehouseType), nullable=False, default=WarehouseType.CLINIC)
    is_active = db.Column(db.Boolean, default=True, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    branch = db.relationship('Branch', backref='warehouses')
    stocks = db.relationship('Stock', backref='warehouse', lazy='dynamic', cascade='all, delete-orphan')

    @property
    def is_main(self):
        return self.warehouse_type == WarehouseType.CENTRAL_MAIN

    def __repr__(self):
        return f'<Warehouse {self.name} ({self.warehouse_type.value})>'

class Product(db.Model):
    __tablename__ = 'products'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False, index=True)
    barcode = db.Column(db.String(50), unique=True, nullable=True, index=True)
    unit = db.Column(db.String(20), nullable=False, default='Adet')
    critical_stock = db.Column(db.Integer, default=10)
    max_stock = db.Column(db.Integer, default=100)
    description = db.Column(db.Text)
    is_active = db.Column(db.Boolean, default=True, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    stocks = db.relationship('Stock', backref='product', lazy='dynamic', cascade='all, delete-orphan')
    request_items = db.relationship('RequestItem', backref='product', lazy='dynamic')
    consumption_items = db.relationship('ConsumptionItem', backref='product', lazy='dynamic')
    stok_giris_items = db.relationship('StokGirisItem', backref='product', lazy='dynamic')

    def __repr__(self):
        return f'<Product {self.name}>'

class Stock(db.Model):
    __tablename__ = 'stocks'
    id = db.Column(db.Integer, primary_key=True)
    product_id = db.Column(db.Integer, db.ForeignKey('products.id'), nullable=False, index=True)
    warehouse_id = db.Column(db.Integer, db.ForeignKey('warehouses.id'), nullable=False, index=True)
    quantity = db.Column(db.Integer, default=0, nullable=False)
    batch_number = db.Column(db.String(50), nullable=True, index=True)
    expiry_date = db.Column(db.Date, nullable=True, index=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    __table_args__ = (db.UniqueConstraint('product_id', 'warehouse_id', 'batch_number', 'expiry_date', name='uq_stock_item'),)

    @property
    def stock_level(self):
        if not hasattr(self, 'product') or not self.product: return 'unknown'
        crit_stock = self.product.critical_stock if self.product.critical_stock is not None else 0
        max_stock = self.product.max_stock if self.product.max_stock is not None else 0
        if self.quantity <= 0: return 'empty'
        if crit_stock > 0 and self.quantity <= crit_stock: return 'critical'
        if crit_stock > 0 and self.quantity <= crit_stock * 2: return 'low'
        if max_stock > 0 and self.quantity > max_stock: return 'over'
        return 'normal'

    @property
    def expiry_status(self):
        if not self.expiry_date: return 'valid'
        today = date.today()
        if self.expiry_date < today: return 'expired'
        if self.expiry_date <= (today + timedelta(days=30)): return 'soon'
        return 'valid'

    def __repr__(self):
        return f'<Stock {(self.product.name if self.product else "N/A")} - {self.quantity}>'

class Request(db.Model):
    __tablename__ = 'requests'
    id = db.Column(db.Integer, primary_key=True)
    request_no = db.Column(db.String(50), unique=True, nullable=False)
    from_warehouse_id = db.Column(db.Integer, db.ForeignKey('warehouses.id'), nullable=False)
    to_warehouse_id = db.Column(db.Integer, db.ForeignKey('warehouses.id'), nullable=False)
    description = db.Column(db.Text)
    status = db.Column(db.Enum(Status), default=Status.PENDING)
    created_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    from_warehouse = db.relationship('Warehouse', foreign_keys=[from_warehouse_id], backref='outgoing_requests')
    to_warehouse = db.relationship('Warehouse', foreign_keys=[to_warehouse_id], backref='incoming_requests')
    user = db.relationship('User', backref='requests')
    items = db.relationship('RequestItem', backref='request', lazy='dynamic', cascade='all, delete-orphan')

    def __repr__(self):
        return f'<Request {self.request_no}>'

class RequestItem(db.Model):
    __tablename__ = 'request_items'
    id = db.Column(db.Integer, primary_key=True)
    request_id = db.Column(db.Integer, db.ForeignKey('requests.id'), nullable=False)
    product_id = db.Column(db.Integer, db.ForeignKey('products.id'), nullable=False)
    quantity = db.Column(db.Integer, nullable=False)  # Talep edilen miktar
    transfer_quantity = db.Column(db.Integer, default=0)  # Transfer edilen miktar (YENİ EKLENDİ)

    def __repr__(self):
        return f'<RequestItem {self.product.name if self.product else "?"} - {self.quantity}>'

class Consumption(db.Model):
    __tablename__ = 'consumptions'
    id = db.Column(db.Integer, primary_key=True)
    consumption_no = db.Column(db.String(50), unique=True, nullable=False)
    warehouse_id = db.Column(db.Integer, db.ForeignKey('warehouses.id'), nullable=False)
    cari_id = db.Column(db.Integer, db.ForeignKey('cariler.id'), nullable=True)
    description = db.Column(db.Text)
    created_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    warehouse = db.relationship('Warehouse', backref='consumptions')
    user = db.relationship('User', backref='consumptions')
    items = db.relationship('ConsumptionItem', backref='consumption', lazy='dynamic', cascade='all, delete-orphan')
    cari = db.relationship('CariKart', backref='consumptions')

    def __repr__(self):
        return f'<Consumption {self.consumption_no}>'

class ConsumptionItem(db.Model):
    __tablename__ = 'consumption_items'
    id = db.Column(db.Integer, primary_key=True)
    consumption_id = db.Column(db.Integer, db.ForeignKey('consumptions.id'), nullable=False)
    product_id = db.Column(db.Integer, db.ForeignKey('products.id'), nullable=False)
    quantity = db.Column(db.Integer, nullable=False)
    batch_number = db.Column(db.String(50))
    expiry_date = db.Column(db.Date, nullable=True)

    def __repr__(self):
        return f'<ConsumptionItem {self.product.name if self.product else "?"} - {self.quantity}>'

class Tedarikci(db.Model):
    __tablename__ = 'tedarikciler'
    id = db.Column(db.Integer, primary_key=True)
    firma_adi = db.Column(db.String(200), nullable=False, unique=True)
    yetkili_kisi = db.Column(db.String(100))
    telefon = db.Column(db.String(20))
    email = db.Column(db.String(120))
    adres = db.Column(db.Text)
    is_active = db.Column(db.Boolean, default=True, nullable=False)
    
    stok_girisleri = db.relationship('StokGiris', backref='tedarikci', lazy='dynamic')

    def __repr__(self):
        return f'<Tedarikci {self.firma_adi}>'

class CariKart(db.Model):
    __tablename__ = 'cariler'
    id = db.Column(db.Integer, primary_key=True)
    ad_soyad = db.Column(db.String(150), nullable=False)
    tip = db.Column(db.Enum(CariTip), nullable=False, default=CariTip.HASTA)
    telefon = db.Column(db.String(20))
    is_active = db.Column(db.Boolean, default=True, nullable=False)

    def __repr__(self):
        return f'<CariKart {self.ad_soyad}>'

class StokGiris(db.Model):
    __tablename__ = 'stok_girisleri'
    id = db.Column(db.Integer, primary_key=True)
    fis_no = db.Column(db.String(50), nullable=True, unique=True, index=True)
    is_faturali = db.Column(db.Boolean, default=True)
    tarih = db.Column(db.DateTime, default=datetime.utcnow)
    fatura_tarihi = db.Column(db.Date, nullable=True)
    aciklama = db.Column(db.Text)
    tedarikci_id = db.Column(db.Integer, db.ForeignKey('tedarikciler.id'), nullable=False)
    warehouse_id = db.Column(db.Integer, db.ForeignKey('warehouses.id'), nullable=False)
    created_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    invoice_file_path = db.Column(db.String(255), nullable=True)

    warehouse = db.relationship('Warehouse', backref='stok_girisleri')
    user = db.relationship('User', backref='stok_girisleri')
    items = db.relationship('StokGirisItem', backref='stok_giris', lazy='dynamic', cascade='all, delete-orphan')
    
    def __repr__(self):
        return f'<StokGiris Fiş No: {self.fis_no}>'

class StokGirisItem(db.Model):
    __tablename__ = 'stok_giris_items'
    id = db.Column(db.Integer, primary_key=True)
    stok_giris_id = db.Column(db.Integer, db.ForeignKey('stok_girisleri.id'), nullable=False)
    product_id = db.Column(db.Integer, db.ForeignKey('products.id'), nullable=False)
    quantity = db.Column(db.Integer, nullable=False)
    birim = db.Column(db.String(20), nullable=False, default='Adet')
    kutu_icerigi = db.Column(db.Integer, nullable=True)
    alis_fiyati = db.Column(db.Numeric(10, 4), nullable=True)
    kdv_orani = db.Column(db.Integer, nullable=False, default=10)
    batch_number = db.Column(db.String(50), nullable=True)
    expiry_date = db.Column(db.Date, nullable=True)

    @property
    def toplam_tutar_kdv_haric(self):
        return (self.quantity or 0) * (Decimal(self.alis_fiyati) if self.alis_fiyati is not None else Decimal(0))
    @property
    def kdv_tutari(self):
        return self.toplam_tutar_kdv_haric * Decimal(self.kdv_orani or 0) / Decimal(100)
    @property
    def toplam_tutar_kdv_dahil(self):
        return self.toplam_tutar_kdv_haric + self.kdv_tutari
    @property
    def birim_maliyet_adet_kdv_haric(self):
        if self.alis_fiyati is None: return None
        price = Decimal(self.alis_fiyati)
        if self.birim == 'Kutu' and self.kutu_icerigi and self.kutu_icerigi > 0:
            return price / Decimal(self.kutu_icerigi)
        return price
        
    def __repr__(self):
        return f'<StokGirisItem {self.product.name if self.product else "?"} - {self.quantity} {self.birim}>'

class ActivityLog(db.Model):
    __tablename__ = 'activity_logs'
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=True)
    timestamp = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)
    action_type = db.Column(db.Enum(LogActionType), nullable=False)
    target_model = db.Column(db.String(50), nullable=True)
    target_id = db.Column(db.Integer, nullable=True)
    details = db.Column(db.Text, nullable=True) # JSON string
    
    user = db.relationship('User', backref='activity_logs')

    def set_details(self, data):
        try:
            self.details = json.dumps(data, ensure_ascii=False, default=str)
        except Exception as e:
            print(f"Error setting log details: {e}")
            self.details = str(data)
            
    def get_details(self):
        try:
            return json.loads(self.details) if self.details else {}
        except json.JSONDecodeError:
            return {'raw_details': self.details}

    def __repr__(self):
        user_info = f"User {self.user_id}" if self.user_id else "System"
        target_info = f" ({self.target_model} ID: {self.target_id})" if self.target_model and self.target_id else ""
        return f'<ActivityLog [{self.timestamp.strftime("%Y-%m-%d %H:%M")}] {user_info} - {self.action_type.value}{target_info}>'

# --- YENİ: Stok Sayım Modelleri ---
class SayimStatus(Enum):
    PENDING = 'Başlatıldı'
    IN_PROGRESS = 'Sayım Yapılıyor'
    COMPLETED = 'Tamamlandı - Farklar Bekliyor'
    APPLIED = 'Farklar Uygulandı'
    
class StockCount(db.Model):
    __tablename__ = 'stock_counts'
    id = db.Column(db.Integer, primary_key=True)
    count_no = db.Column(db.String(50), unique=True, nullable=False, index=True)
    warehouse_id = db.Column(db.Integer, db.ForeignKey('warehouses.id'), nullable=False)
    start_date = db.Column(db.DateTime, default=datetime.utcnow)
    end_date = db.Column(db.DateTime, nullable=True)
    status = db.Column(db.Enum(SayimStatus), default=SayimStatus.PENDING)
    created_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    description = db.Column(db.Text)
    
    warehouse = db.relationship('Warehouse', backref='stock_counts')
    user = db.relationship('User', backref='initiated_counts')
    items = db.relationship('StockCountItem', backref='stock_count', lazy='dynamic', cascade='all, delete-orphan')

    def __repr__(self):
        return f'<StockCount {self.count_no} ({self.warehouse.name if self.warehouse else "?"})>'

class StockCountItem(db.Model):
    __tablename__ = 'stock_count_items'
    id = db.Column(db.Integer, primary_key=True)
    stock_count_id = db.Column(db.Integer, db.ForeignKey('stock_counts.id'), nullable=False)
    product_id = db.Column(db.Integer, db.ForeignKey('products.id'), nullable=False)
    system_quantity = db.Column(db.Integer, nullable=False) # Sayım başlatıldığında sistemdeki miktar
    counted_quantity = db.Column(db.Integer, nullable=True) # Sayım sonrası girilen miktar
    batch_number = db.Column(db.String(50), nullable=True)
    expiry_date = db.Column(db.Date, nullable=True)
    
    product = db.relationship('Product', backref='stock_count_items')

    @property
    def difference(self):
        # Sayım yapıldıysa farkı hesapla
        if self.counted_quantity is not None:
            return (self.counted_quantity or 0) - self.system_quantity
        return None 

    def __repr__(self):
        return f'<StockCountItem {self.product.name if self.product else "?"} - Sys:{self.system_quantity}>'
# --- /YENİ: Stok Sayım Modelleri ---