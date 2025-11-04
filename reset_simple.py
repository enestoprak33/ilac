from app import app, db
from models import User, Product, Warehouse, Branch, Stock, Request, RequestItem, Consumption, ConsumptionItem, UserRole

def reset_database_simple():
    with app.app_context():
        print("🗑️ Geçici veriler temizleniyor...")
        
        # Sadece geçici verileri sil (kullanıcı, depo, şube korunsun)
        ConsumptionItem.query.delete()
        Consumption.query.delete()
        RequestItem.query.delete()
        Request.query.delete()
        Stock.query.delete()
        Product.query.delete()
        
        db.session.commit()
        print("✅ Tüm geçici veriler silindi! (Kullanıcılar, depolar ve şubeler korundu)")

if __name__ == "__main__":
    reset_database_simple()