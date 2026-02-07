<div align="center">

# 📊 LogoPuantageOperator

[🇹🇷 Türkçe](#-türkçe) | [🇬🇧 English](#-english)

</div>

---

# 🇹🇷 Türkçe

Bu proje, **Cey Holding İnsan Kaynakları** departmanının Logo Bordro programındaki puantajların uygun bir şekilde geçebilmesi için oluşturulmuş, içerisinde çeşitli hesaplamalar barındıran bir veri yönetim ve raporlama uygulamasıdır.

## 🎯 Proje Amacı

Temel amaç, personel puantaj verilerinin (normal çalışma, fazla mesai, izinler vb.) doğru bir şekilde sisteme girilmesini sağlamak, bu verileri **görsel bir takvim arayüzü** üzerinden yönetmek ve sonuçları Logo Bordro programı ile uyumlu formatlarda raporlamaktır.

## 🚀 Özellikler

*   **🔐 Kullanıcı Girişi:** Güvenli kullanıcı adı ve şifre ile giriş (Yetkilendirme mekanizması mevcuttur).
*   **💻 Veri İşleme Arayüzü:**
    *   Personel seçimi ve sicil bilgisi görüntüleme.
    *   Görsel takvim üzerinde çalışma tiplerinin **renk kodları** ile gösterimi.
    *   **Tekli ve Çoklu Seçim Modu:** Gün bazlı veya toplu veri girişi imkanı.
    *   Çeşitli çalışma tipleri desteği (Normal Gün, Hafta Tatili, Fazla Mesai, Yıllık İzin, Rapor, vb.).
*   **📊 Raporlama Modülü:**
    *   Farklı formatlarda rapor seçenekleri (Kişi Toplam Saatleri, Sicil Bazlı Puantaj, Tahakkuk Raporu vb.).
    *   Tarih aralığına göre filtreleme.
    *   **Dışa Aktarım:** Raporların 📄 **PDF** ve 📗 **Excel** formatında kaydedilebilmesi.
*   **🗄️ Veritabanı Entegrasyonu:** SQL Server veritabanı üzerinden personel ve puantaj verilerinin yönetimi.

## 🛠️ Teknolojiler

Bu proje aşağıdaki teknolojiler kullanılarak geliştirilmiştir:

*   **Dil:** C# (.NET Framework 4.7.2)
*   **Arayüz:** Windows Forms (WinForms)
*   **Veritabanı:** Microsoft SQL Server
*   **Kütüphaneler:**
    *   `OfficeOpenXml` (EPPlus): Excel dışa aktarım işlemleri için.
    *   `iTextSharp` (iText7): PDF raporlama işlemleri için.

## 📂 Proje Yapısı

Proje, temiz mimari prensiplerine uygun olarak yeniden yapılandırılmıştır:

*   **Forms:** Uygulamanın grafiksel arayüzleri (`oturumFormu`, `veriIslemeFormu`, `raporlamaFormu`).
*   **DataAccess:** Veritabanı bağlantı ve sorgu işlemlerini yürüten sınıflar (`DBManager`).
*   **Models:** Veri modelleri (`Users`).
*   **Utilities:** Helper ve araç sınıfları (`Logger`).

## ⚙️ Kurulum ve Konfigürasyon

1.  Proje dosyalarını yerel diskinize kopyalayın.
2.  Visual Studio ile `LogoPuantageOperator.sln` dosyasını açın.
3.  **Veritabanı Ayarları:**
    *   Proje dizininde `App.config.example` dosyasını bulun ve adını `App.config` olarak değiştirin.
    *   Bu dosya içerisindeki bağlantı dizesini (Connection String) kendi SQL Server yapılandırmanıza göre güncelleyin.
    *   ⚠️ **Dikkat:** `App.config` dosyası `.gitignore` dosyasında tanımlıdır ve kişisel veritabanı bilgilerinizi içerdiği için GitHub reposuna gönderilmez.
4.  Projeyi derleyin ve çalıştırın.

---

# 🇬🇧 English

This project is a data management and reporting application created to ensure that the time and attendance records in the **Cey Holding Human Resources** Logo Payroll program are transferred appropriately, containing various calculations.

## 🎯 Project Purpose

The main purpose is to ensure that personnel attendance data (normal work, overtime, leaves, etc.) is entered into the system correctly, to manage this data via a **visual calendar interface**, and to report the results in formats compatible with the Logo Payroll program.

## 🚀 Features

*   **🔐 User Login:** Login with secure username and password (Authorization mechanism available).
*   **💻 Data Processing Interface:**
    *   Personnel selection and registry information viewing.
    *   Display of work types with **color codes** on a visual calendar.
    *   **Single and Multi-Selection Mode:** Opportunity for day-based or collective data entry.
    *   Support for various work types (Normal Day, Weekend Holiday, Overtime, Annual Leave, Report, etc.).
*   **📊 Reporting Module:**
    *   Report options in different formats (Person Total Hours, Registry Based Scorecard, Accrual Report, etc.).
    *   Filtering by date range.
    *   **Export:** Ability to save reports in 📄 **PDF** and 📗 **Excel** formats.
*   **🗄️ Database Integration:** Management of personnel and attendance data via SQL Server database.

## 🛠️ Technologies

This project was developed using the following technologies:

*   **Language:** C# (.NET Framework 4.7.2)
*   **Interface:** Windows Forms (WinForms)
*   **Database:** Microsoft SQL Server
*   **Libraries:**
    *   `OfficeOpenXml` (EPPlus): For Excel export operations.
    *   `iTextSharp` (iText7): For PDF reporting operations.

## 📂 Project Structure

The project has been restructured in accordance with clean architecture principles:

*   **Forms:** Graphical interfaces of the application (`oturumFormu`, `veriIslemeFormu`, `raporlamaFormu`).
*   **DataAccess:** Classes handling database connection and query operations (`DBManager`).
*   **Models:** Data models (`Users`).
*   **Utilities:** Helper and tool classes (`Logger`).

## ⚙️ Installation and Configuration

1.  Copy the project files to your local disk.
2.  Open the `LogoPuantageOperator.sln` file with Visual Studio.
3.  **Database Settings:**
    *   Find the `App.config.example` file in the project directory and rename it to `App.config`.
    *   Update the connection string (Connection String) in this file according to your own SQL Server configuration.
    *   ⚠️ **Attention:** The `App.config` file is defined in the `.gitignore` file and is not sent to the GitHub repo because it contains your personal database information.
4.  Build and run the project.

---
**Developer Note:** This project is designed specifically for Cey Holding internal processes. Data security and accuracy are essential.
