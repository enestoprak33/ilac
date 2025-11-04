import os
import sys
import subprocess
import socket
import time

def get_local_ip():
    """Bilgisayarın yerel IP adresini otomatik olarak bul"""
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        local_ip = s.getsockname()[0]
        s.close()
        return local_ip
    except:
        return "127.0.0.1"

def build_exe():
    """EXE dosyasını oluştur"""
    print("🔨 ESNAN-İTS EXE Oluşturuluyor...")
    print("Bu işlem 2-5 dakika sürebilir, lütfen bekleyin...")
    print("-" * 60)
    
    # PyInstaller komutu - Daha basit ve güvenli
    build_cmd = [
        sys.executable,  # Mevcut Python interpreter'ı kullan
        "-m",
        "PyInstaller",
        "--name=ESNAN-İTS",
        "--onefile",
        "--windowed",
        "--clean",
        "--noconfirm",
        "--add-data=templates;templates",
        "--add-data=static;static",
        "--hidden-import=flask",
        "--hidden-import=flask_sqlalchemy", 
        "--hidden-import=flask_login",
        "--hidden-import=sqlalchemy",
        "--hidden-import=pandas",
        "--hidden-import=openpyxl",
        "--hidden-import=reportlab",
        "--hidden-import=reportlab.pdfbase.ttfonts",
        "--hidden-import=barcode",
        "app.py"
    ]
    
    try:
        print("PyInstaller çalıştırılıyor...")
        
        # Build işlemini başlat (real-time output)
        process = subprocess.Popen(
            build_cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1,
            universal_newlines=True
        )
        
        # Real-time output oku
        while True:
            output = process.stdout.readline()
            if output == '' and process.poll() is not None:
                break
            if output:
                print(output.strip())
        
        return_code = process.poll()
        
        if return_code == 0:
            print("\n" + "="*60)
            print("✅ EXE BAŞARIYLA OLUŞTURULDU!")
            print("="*60)
            
            # IP bilgisini göster
            local_ip = get_local_ip()
            print(f"📍 Yerel Erişim:    http://localhost:5000")
            print(f"🌐 Yerel Ağ Erişimi: http://{local_ip}:5000")
            print("\n🚀 Çalıştırmak için:")
            print("   'dist/ESNAN-İTS.exe' dosyasını çift tıklayın")
            print(f"\n💡 Diğer cihazlardan: http://{local_ip}:5000")
            
        else:
            print(f"\n❌ Build hatası! Return code: {return_code}")
            
    except Exception as e:
        print(f"❌ Beklenmeyen hata: {e}")
        import traceback
        traceback.print_exc()

def main():
    """Ana fonksiyon"""
    print("="*60)
    print("🚀 ESNAN-İTS EXE OLUŞTURUCU")
    print("="*60)
    
    # EXE oluştur
    build_exe()
    
    # Kapanmadan önce bekle
    print("\n" + "="*60)
    input("⏎ Çıkmak için Enter tuşuna basın...")

if __name__ == '__main__':
    main()