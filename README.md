# 🦁 ZooManager Desktop — Hayvanat Bahçesi Yönetim Sistemi

Modern **Flat UI** tasarımına ve **katmanlı mimariye** sahip, **C# Windows Forms** ve **MS Access (.accdb)** tabanlı ilişkisel veritabanı yönetim uygulaması.

---

## 📸 Uygulama Ekran Görüntüleri

**1. Genel Bakış ve Canlı İstatistikler**

<img width="1912" height="1012" alt="image" src="https://github.com/user-attachments/assets/ec0d7655-f5cd-44a0-89ba-5cda65758b88" />

**2. Hayvan Yönetimi**

<img width="1917" height="1015" alt="image" src="https://github.com/user-attachments/assets/4fe39481-0710-4c1f-bb45-ef543b79896c" />

**3. Gösteri Planlama (M:N İlişkiler)**

<img width="1916" height="1016" alt="image" src="https://github.com/user-attachments/assets/25addb5e-0822-404d-9ca5-6351a3d55c75" />

## 🚀 Öne Çıkan Özellikler

 * **Canlı İstatistik ve BI Dashboard:** Toplam hayvan, aktif eğitmen, planlı gösteri ve gösteri alanı sayılarını anlık özetler; **GDI+ tabanlı dinamik Donut (cinsiyet dağılımı) ve Bar (eğitmen iş yükü) grafikleri** ile `INNER JOIN` destekli hayvan-eğitmen özet tablosunu canlı olarak sunar.
   
* **SHA-256 Kimlik Doğrulama ve Rol Tabanlı Yetkilendirme:** Kullanıcı parolalarını geri döndürülemez `SHA-256` özetleriyle saklar; `Admin` ve `Personel` rollerine göre menü erişimlerini dinamik olarak kısıtlar.
  
* **PDF Gösteri Bileti ve Satış Denetim Kaydı (Audit Log):** Seçili gösteriler için QR/doğrulama desenli ve benzersiz numaralı resmi PDF bilet üretir; kesilen her bileti `BILET_SATIS_LOG` tablosuna kaydederek anlık ciro raporu ve CSV çıktısı sağlar.
  
* **Modüler Yönetim Ekranları (`UserControls`):**
  * **Hayvan Yönetimi:** Canlı arama/filtreleme (Ad, Irk, Kod), `ComboBox` ile sorumlu eğitmen atama ve tam CRUD işlemleri.
  * **Eğitmen Yönetimi:** Eğitmen kayıtları ve çok değerli nitelik (`EGITMEN_TELEFON`) kapsamında tek eğitmene birden fazla iletişim numarası ekleme/silme.
  * **Gösteri Yönetimi:** Tarih (`DateTimePicker`), saat (`HH:mm`), bilet fiyatı ve gösteri programı yönetimi.
  * **Gösteri Alanları:** Salon adresleri ve oturma kapasitesi yönetimi.
  * **Gösteri Planlama (M:N İlişkiler):** `HAYVAN_GOSTERI`, `EGITMEN_GOSTERI` ve `GOSTERI_ALAN` ara tablolarını `INNER JOIN` ile kod yerine gerçek isimlerle eşleştirme.
    
* **Excel (CSV) Rapor Dışa Aktarma:** Tüm modüllerdeki tabloları Türkçe karakter uyumlu (`UTF-8 BOM`) formatta tek tıkla `.csv` olarak dışa aktarma ve doğrudan Excel'de açma.
  
* **Güvenli Veri Erişimi:** SQL Injection koruması için parametreli `OleDbCommand` sorguları (`DatabaseHelper`).

---

## 🏗️ Proje Mimarisi

    ZooManagementApp/
    ├── DataAccess/
    │   ├── DatabaseHelper.cs    # Parametreli OleDb bağlantı ve sorgu yönetimi
    │   ├── SecurityHelper.cs    # SHA-256 parola hashleme ve rol tabanlı oturum yönetimi
    │   ├── PdfTicketPrinter.cs  # QR kodlu resmi PDF bilet üretimi ve satış loglama
    │   └── CsvExporter.cs       # DataGridView -> UTF-8 BOM CSV dışa aktarma
    ├── Models/
    │   ├── Hayvan.cs            # Hayvan varlık sınıfı
    │   └── Egitmen.cs           # Eğitmen varlık sınıfı
    ├── UserControls/
    │   ├── UcDashboard.cs       # Ana sayfa GDI+ Donut/Bar grafikleri ve özet kartları
    │   ├── UcHayvanlar.cs       # Hayvan CRUD ve canlı filtreleme modülü
    │   ├── UcEgitmenler.cs      # Eğitmen CRUD ve çok değerli telefon yönetimi
    │   ├── UcGosteriler.cs      # Gösteri, fiyat, PDF bilet kesimi ve ciro raporu
    │   ├── UcAlanlar.cs         # Gösteri alanları ve kapasite yönetimi
    │   └── UcPlanlama.cs        # M:N ilişkisel eşleştirme modülü
    ├── FrmLogin.cs              # Rol tabanlı kullanıcı giriş ekranı
    ├── Form1.cs                 # Modern kenar çubuğu (Sidebar) ana kabuğu
    └── Program.cs               # Uygulama giriş noktası

---
## 🗄️ Veritabanı Yapısı (10 İlişkisel Tablo)

| Tablo Adı | Türü | Açıklama |
| :--- | :--- | :--- |
| `HAYVAN` | Ana Varlık | Hayvan bilgileri ve sorumlu eğitmen referansı (`KimlikNo`) |
| `EGITMEN` | Ana Varlık | Eğitmen kimlik, ad soyad ve yaş bilgileri |
| `GOSTERI` | Ana Varlık | Gösteri numarası, adı, bilet fiyatı, tarihi ve saati |
| `GOSTERI_ALANI` | Ana Varlık | Alan numarası, konumu/adresi ve oturma kapasitesi |
| `EGITMEN_TELEFON` | Çok Değerli Nitelik | Eğitmenlere ait birden fazla telefon numarası kaydı |
| `HAYVAN_GOSTERI` | M:N Ara Tablo | Gösterilerde yer alan hayvan eşleşmeleri |
| `EGITMEN_GOSTERI` | M:N Ara Tablo | Gösterileri yöneten eğitmen eşleşmeleri |
| `GOSTERI_ALAN` | M:N Ara Tablo | Gösterilerin düzenlendiği alan eşleşmeleri |
| `KULLANICILAR` | Güvenlik & Yetki | Kullanıcı adı, SHA-256 parola özeti ve rol (`Admin` / `Personel`) bilgileri |
| `BILET_SATIS_LOG` | Denetim Kaydı | Kesilen PDF biletlerin numarası, tutarı, kesen personel ve zaman damgası |

---

## 🛠️ Kullanılan Teknolojiler

- **Dil & Framework:** C# / Windows Forms (`.NET`)
- **Veritabanı:** Microsoft Access (`.accdb` — `System.Data.OleDb`)
- **Grafik & Çıktı:** GDI+ (`System.Drawing`) & `System.Drawing.Printing` (Native PDF)
- **Güvenlik:** `System.Security.Cryptography` (`SHA-256`)
- **Geliştirme Ortamı:** Visual Studio 2026

---

## ⚙️ Kurulum ve Çalıştırma

1. Depoyu bilgisayarınıza klonlayın:
   `git clone https://github.com/enescelik20071900-byte/ZooManager-Desktop.git`
2. `ZooManagementApp.slnx` dosyasını Visual Studio ile açın.
3. `ZooManagementSystem.accdb` veritabanı dosyasının proje çıktı dizininde (`bin\x64\Debug\`) bulunduğundan emin olun.
4. Platform hedefini **x64** (veya sisteminizdeki Microsoft Access Database Engine sürümüne göre **x86**) seçip `F5` ile başlatın.
5. **Demo Giriş Hesapları:**
   - **Yönetici (Tam Erişim):** `admin` / `1234`
   - **Gişe Personeli (Kısıtlı Erişim):** `personel` / `1234`

---



1. Depoyu bilgisayarınıza klonlayın:
   `git clone https://github.com/enescelik20071900-byte/ZooManager-Desktop.git`
2. `ZooManagementApp.slnx` dosyasını Visual Studio ile açın.
3. `ZooManagementSystem.accdb` veritabanı dosyasının proje çıktı dizininde (`bin\x64\Debug\`) bulunduğundan emin olun.
4. Platform hedefini **x64** (veya sisteminizdeki Microsoft Access Database Engine sürümüne göre **x86**) seçip `F5` ile başlatın.
