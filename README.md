# LogoPuantageOperator

Bu proje, Cey Holding İnsan Kaynakları departmanının Logo Bordro programındaki puantajların uygun bir şekilde geçebilmesi için oluşturulmuş, içerisinde çeşitli hesaplamalar barındıran bir veri yönetim ve raporlama uygulamasıdır.

## Proje Amacı

Temel amaç, personel puantaj verilerinin (normal çalışma, fazla mesai, izinler vb.) doğru bir şekilde sisteme girilmesini sağlamak, bu verileri görsel bir takvim arayüzü üzerinden yönetmek ve sonuçları Logo Bordro programı ile uyumlu formatlarda raporlamaktır.

## Özellikler

*   **Kullanıcı Girişi:** Güvenli kullanıcı adı ve şifre ile giriş (Yetkilendirme mekanizması mevcuttur).
*   **Veri İşleme Arayüzü:**
    *   Personel seçimi ve sicil bilgisi görüntüleme.
    *   Görsel takvim üzerinde çalışma tiplerinin renk kodları ile gösterimi.
    *   **Tekli ve Çoklu Seçim Modu:** Gün bazlı veya toplu veri girişi imkanı.
    *   Çeşitli çalışma tipleri desteği (Normal Gün, Hafta Tatili, Fazla Mesai, Yıllık İzin, Rapor, vb.).
*   **Raporlama Modülü:**
    *   Farklı formatlarda rapor seçenekleri (Kişi Toplam Saatleri, Sicil Bazlı Puantaj, Tahakkuk Raporu vb.).
    *   Tarih aralığına göre filtreleme.
    *   **Dışa Aktarım:** Raporların PDF ve Excel formatında kaydedilebilmesi.
*   **Veritabanı Entegrasyonu:** SQL Server veritabanı üzerinden personel ve puantaj verilerinin yönetimi.

## Teknolojiler

Bu proje aşağıdaki teknolojiler kullanılarak geliştirilmiştir:

*   **Dil:** C# (.NET Framework 4.7.2)
*   **Arayüz:** Windows Forms (WinForms)
*   **Veritabanı:** Microsoft SQL Server
*   **Kütüphaneler:**
    *   `OfficeOpenXml` (EPPlus): Excel dışa aktarım işlemleri için.
    *   `iTextSharp` (iText7): PDF raporlama işlemleri için.

## Proje Yapısı

Proje, temiz mimari prensiplerine uygun olarak yeniden yapılandırılmıştır:

*   **Forms:** Uygulamanın grafiksel arayüzleri (`oturumFormu`, `veriIslemeFormu`, `raporlamaFormu`).
*   **DataAccess:** Veritabanı bağlantı ve sorgu işlemlerini yürüten sınıflar (`DBManager`).
*   **Models:** Veri modelleri (`Users`).
*   **Utilities:** Helper ve araç sınıfları (`Logger`).

## Kurulum ve Konfigürasyon

1.  Proje dosyalarını yerel diskinize kopyalayın.
2.  Visual Studio ile `LogoPuantageOperator.sln` dosyasını açın.
3.  **Veritabanı Ayarları:**
    *   Proje dizininde `App.config.example` dosyasını bulun ve adını `App.config` olarak değiştirin.
    *   Bu dosya içerisindeki bağlantı dizesini (Connection String) kendi SQL Server yapılandırmanıza göre güncelleyin.
    *   **Dikkat:** `App.config` dosyası `.gitignore` dosyasında tanımlıdır ve kişisel veritabanı bilgilerinizi içerdiği için GitHub reposuna gönderilmez.
4.  Projeyi derleyin ve çalıştırın.

---
**Geliştirici Notu:** Bu proje Cey Holding iç süreçlerine özel olarak tasarlanmıştır. Veri güvenliği ve doğruluğu esastır.
