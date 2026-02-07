using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using iText.Kernel.Colors;
using iText.Kernel.Font;
using iText.Layout.Borders;
using iText.Layout.Element;
using iText.Layout.Properties;
using OfficeOpenXml.Style;
using OfficeOpenXml;
using static iText.Kernel.Font.PdfFontFactory;
using LicenseContext = OfficeOpenXml.LicenseContext;
using Color = System.Drawing.Color;
using iText.Kernel.Pdf;
using iText.Kernel.Geom;
using iText.Layout;
using iText.IO.Font;
using Path = System.IO.Path;

using LogoPuantageOperator.DataAccess;

namespace LogoPuantageOperator.Forms
{
    public partial class raporlamaFormu : Form
    {
        #region Başlangıçta Tanımlanan Değişkenler
        public int secilenfirmaId, secilenisyeriId;
        public string secilenRapor, raporBaslangic, raporBitis, kullaniciAdi;
        List<string> raporListesi;  
        DataTable raporSonucu;     
        DBManager dbM;
        private veriIslemeFormu veriIslemFormuReference;       
        #endregion

        #region Raporlama Formu İlk Oluşturulma Anında Yapılanlar
        public raporlamaFormu(veriIslemeFormu islemEkraniRef, int firmaId, int isyeriId)
        {
            InitializeComponent();
            this.veriIslemFormuReference = islemEkraniRef;
            secilenfirmaId = firmaId;
            secilenisyeriId = isyeriId;
            raporListesi = new List<string>()
            {
                "Kişi Toplam Saatleri",
                "Kişi Toplam Günleri",
                "Sicil Bazlı Puantaj Verisi",
                "Sicil Bazlı Puantaj Verisi(Tarihe Göre Sıralı)",
                "Sicil Bazlı Boş Puantaj Verisi",
                "Tahakkuk Raporu"
            };
        }
        #endregion

        #region Raporlama Formu Kapatıldığında Olanlar
        private void raporlamaFormu_FormClosing(object sender, FormClosingEventArgs e)
        {
            Application.Exit();
        }
        #endregion

        #region İşlem Ekranına Geri Dön Butonuna Tıklanınca Olanlar
        private void btnIslemEkraninaDon_Click(object sender, EventArgs e)
        {
            veriIslemFormuReference.radioRaporOlusturmaModu.Checked = false;
            veriIslemFormuReference.Show();
            this.Hide();
        }
        #endregion

        #region Raporlama Formu İlk Yüklendiğinde Olanlar
        private void raporlamaFormu_Load(object sender, EventArgs e)
        {
            veriIslemeFormu.StilVerDataGridView(dgRaporlar);
            dgRaporlar.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgRaporlar.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            dgRaporlar.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            dgRaporlar.AutoResizeColumns();
            raporlarBox.DataSource = raporListesi;
        }
        #endregion

        #region Rapor Getir Butonuna Tıklanınca Olanlar
        private void raporGetirButonu_Click(object sender, EventArgs e)
        {
            dbM = new DBManager();
            raporBaslangic = raporBaslangicTarihi.Value.ToString("yyyy-MM-dd");
            raporBitis = raporBitisTarihi.Value.ToString("yyyy-MM-dd");
            if (secilenRapor == "Kişi Toplam Saatleri")
            {
                raporSonucu = dbM.ExecuteDataTable($"DECLARE @FirmaId INT = {secilenfirmaId}; " +
                    $"\r\nDECLARE @IsyeriId INT = {secilenisyeriId}; " +
                    $"\r\nDECLARE @Baslangic DATE = '{raporBaslangic}'; " +
                    $"\r\nDECLARE @Bitis DATE = '{raporBitis}'; " +
                    $"\r\nSELECT   " +
                    $"\r\n    P.SicilNo AS [Sicil No],  " +
                    $"\r\n    S.Ad + ' ' + S.Soyad AS [Adı Soyadı],  " +
                    $"\r\n    ISNULL([NG], 0) AS NG,  " +
                    $"\r\n    ISNULL([HT], 0) AS HT,  " +
                    $"\r\n    ISNULL([Eİ], 0) AS [Eİ],  " +
                    $"\r\n    ISNULL([Öİ], 0) AS [Öİ],  " +
                    $"\r\n    ISNULL([Dİ], 0) AS [Dİ],  " +
                    $"\r\n    ISNULL([Yİ], 0) AS [Yİ],  " +
                    $"\r\n    ISNULL([RT], 0) AS RT,  " +
                    $"\r\n    ISNULL([D], 0) AS D,  " +
                    $"\r\n    ISNULL([Üİ], 0) AS [Üİ],  " +
                    $"\r\n    ISNULL([R], 0) AS R,  " +
                    $"\r\n    ISNULL([RR], 0) AS RR,  " +
                    $"\r\n    ISNULL([FM1], 0) AS FM1,  " +
                    $"\r\n    ISNULL([HTM], 0) AS HTM,  " +
                    $"\r\n    ISNULL([B], 0) AS B,  " +
                    $"\r\n    ISNULL([BB], 0) AS BB,  " +
                    $"\r\n    ISNULL([BBF], 0) AS BBF,  " +
                    $"\r\n    ISNULL([A], 0) AS A,  " +
                    $"\r\n    ISNULL([AA], 0) AS AA,  " +
                    $"\r\n    ISNULL([AAF], 0) AS AAF  " +
                    $"\r\nFROM " +
                    $"\r\n(\r\n    SELECT  " +
                    $"\r\n        S.SicilNo,  " +
                    $"\r\n        V.CalismaTipi,  " +
                    $"\r\n        CAST(V.Saat AS decimal(10,2)) AS Saat  " +
                    $"\r\n    FROM Siciller S" +
                    $"\r\n    LEFT JOIN VeriGirisleri V " +
                    $"\r\n        ON S.SicilNo = V.SicilNo " +
                    $"\r\n       AND V.Tarih BETWEEN @Baslangic AND @Bitis" +
                    $"\r\n    WHERE " +
                    $"\r\n        S.Firma = @FirmaId " +
                    $"\r\n        AND S.Isyeri = @IsyeriId " +
                    $"\r\n        AND S.IseGirisTarihi <= @Bitis " +
                    $"\r\n        AND (S.IstenCikisTarihi IS NULL OR S.IstenCikisTarihi >= @Baslangic)" +
                    $"\r\n) AS SourceTable  " +
                    $"\r\nPIVOT  " +
                    $"\r\n(\r\n    SUM(Saat)  " +
                    $"\r\n    FOR CalismaTipi IN ([NG], [FM1], [HT], [RT], [Yİ], [Üİ], [R], [Öİ], [Eİ], [D],  " +
                    $"\r\n                        [B], [BB], [BBF], [A], [HTM], [Dİ], [AA], [AAF], [RR])\r\n) AS P " +
                    $"\r\nINNER JOIN Siciller S ON S.SicilNo = P.SicilNo " +
                    $"\r\nORDER BY [Adı Soyadı]");
            }
            else if (secilenRapor == "Kişi Toplam Günleri")
            {
                raporSonucu = dbM.ExecuteDataTable($"DECLARE @FirmaId INT = {secilenfirmaId}; " +
                    $"\r\nDECLARE @IsyeriId INT = {secilenisyeriId}; " +
                    $"\r\nDECLARE @Baslangic DATE = '{raporBaslangic}'; " +
                    $"\r\nDECLARE @Bitis DATE = '{raporBitis}'; " +
                    $"\r\n\r\nWITH FirmalarTekil AS ( " +
                    $"\r\n    SELECT FirmaId, MAX(FirmaIsim) AS FirmaIsim " +
                    $"\r\n    FROM Firmalar " +
                    $"\r\n    GROUP BY FirmaId \r\n),  " +
                    $"\r\nIsyeriTekil AS ( " +
                    $"\r\n    SELECT FirmaId, IsyeriId, MAX(Isyeri) AS IsyeriAdi " +
                    $"\r\n    FROM FirmaIsyeri " +
                    $"\r\n    GROUP BY FirmaId, IsyeriId " +
                    $"\r\n)  \r\n\r\nSELECT  " +
                    $"\r\n    S.SicilNo AS [Sicil No], " +
                    $"\r\n    S.Ad + ' ' + S.Soyad AS [Adı Soyadı], " +
                    $"\r\n    F.FirmaIsim AS [Firma], " +
                    $"\r\n    I.IsyeriAdi AS [İşyeri], " +
                    $"\r\n    ISNULL([NG], 0) AS NG, " +
                    $"\r\n    ISNULL([HT], 0) AS HT, " +
                    $"\r\n    ISNULL([Eİ], 0) AS [Eİ], " +
                    $"\r\n    ISNULL([Öİ], 0) AS [Öİ], " +
                    $"\r\n    ISNULL([Dİ], 0) AS [Dİ], " +
                    $"\r\n    ISNULL([Yİ], 0) AS [Yİ], " +
                    $"\r\n    ISNULL([RT], 0) AS RT, " +
                    $"\r\n    ISNULL([D], 0) AS D, " +
                    $"\r\n    ISNULL([Üİ], 0) AS [Üİ], " +
                    $"\r\n    ISNULL([R], 0) AS R, " +
                    $"\r\n    ISNULL([RR], 0) AS RR, " +
                    $"\r\n    ISNULL([FM1], 0) AS FM1, " +
                    $"\r\n    ISNULL([HTM], 0) AS HTM, " +
                    $"\r\n    ISNULL([B], 0) AS B, " +
                    $"\r\n    ISNULL([BB], 0) AS BB, " +
                    $"\r\n    ISNULL([BBF], 0) AS BBF, " +
                    $"\r\n    ISNULL([A], 0) AS A, " +
                    $"\r\n    ISNULL([AA], 0) AS AA, " +
                    $"\r\n    ISNULL([AAF], 0) AS AAF \r\nFROM (" +
                    $"\r\n    SELECT  \r\n        S.SicilNo, " +
                    $"\r\n        V.CalismaTipi, " +
                    $"\r\n        V.Tarih " +
                    $"\r\n    FROM Siciller S " +
                    $"\r\n    LEFT JOIN VeriGirisleri V " +
                    $"\r\n        ON S.SicilNo = V.SicilNo " +
                    $"\r\n       AND V.Tarih BETWEEN @Baslangic AND @Bitis" +
                    $"\r\n    WHERE " +
                    $"\r\n        S.Firma = @FirmaId " +
                    $"\r\n        AND S.Isyeri = @IsyeriId " +
                    $"\r\n        AND S.IseGirisTarihi <= @Bitis " +
                    $"\r\n        AND (S.IstenCikisTarihi IS NULL OR S.IstenCikisTarihi >= @Baslangic)" +
                    $"\r\n) AS SourceTable " +
                    $"\r\nPIVOT (\r\n    COUNT(Tarih) " +
                    $"\r\n    FOR CalismaTipi IN (" +
                    $"\r\n        [NG], [FM1], [HT], [RT], [Yİ], [Üİ], [R], [Öİ], [Eİ], [D],  " +
                    $"\r\n        [B], [BB], [BBF], [A], [HTM], [Dİ], [AA], [AAF],[RR]" +
                    $"\r\n    )\r\n) AS PivotTable " +
                    $"\r\nINNER JOIN Siciller S ON PivotTable.SicilNo = S.SicilNo " +
                    $"\r\nLEFT JOIN FirmalarTekil F ON F.FirmaId = S.Firma " +
                    $"\r\nLEFT JOIN IsyeriTekil I ON I.FirmaId = S.Firma AND I.IsyeriId = S.Isyeri " +
                    $"\r\nORDER BY [Adı Soyadı]");
            }
            else if (secilenRapor == "Sicil Bazlı Puantaj Verisi")
            {
                raporSonucu = dbM.ExecuteDataTable($"DECLARE @Baslangic DATE = '{raporBaslangic}';" +
                    $"\r\nDECLARE @Bitis DATE = '{raporBitis}';" +
                    $"\r\nDECLARE @Firma INT = {secilenfirmaId};" +
                    $"\r\nDECLARE @Isyeri INT = {secilenisyeriId};" +
                    $"\r\nDECLARE @cols NVARCHAR(MAX) = '';" +
                    $"\r\nDECLARE @colsWithISNULL NVARCHAR(MAX) = '';" +
                    $"\r\nSELECT " +
                    $"\r\n    @cols = STRING_AGG(QUOTENAME(CONVERT(varchar, Tarih, 104)), ',')," +
                    $"\r\n    @colsWithISNULL = STRING_AGG('ISNULL(P.' + QUOTENAME(CONVERT(varchar, Tarih, 104)) + ', '''') AS ' + QUOTENAME(CONVERT(varchar, Tarih, 104)), ', ')" +
                    $"\r\nFROM (" +
                    $"\r\n    SELECT DATEADD(DAY, number, @Baslangic) AS Tarih" +
                    $"\r\n    FROM master..spt_values" +
                    $"\r\n    WHERE type = 'P' AND DATEADD(DAY, number, @Baslangic) <= @Bitis" +
                    $"\r\n) AS Gunler;" +
                    $"\r\n\r\nDECLARE @sql NVARCHAR(MAX) = '" +
                    $"\r\nSELECT  " +
                    $"\r\n    P.SicilNo AS [Sicil No], " +
                    $"\r\n    S.Ad + '' '' + S.Soyad AS [Adı Soyadı], " +
                    $"\r\n    ' + @colsWithISNULL + '" +
                    $"\r\nFROM (\r\n    SELECT  " +
                    $"\r\n        S.SicilNo, " +
                    $"\r\n        CONVERT(varchar, T.Tarih, 104) AS Tarih, " +
                    $"\r\n        V.CalismaTipi + '' - '' + CAST(V.Saat AS varchar) AS CalismaTipi" +
                    $"\r\n    FROM Siciller S" +
                    $"\r\n    CROSS JOIN (" +
                    $"\r\n        SELECT DATEADD(DAY, number, @Baslangic) AS Tarih" +
                    $"\r\n        FROM master..spt_values" +
                    $"\r\n        WHERE type = ''P'' AND DATEADD(DAY, number, @Baslangic) <= @Bitis\r\n    ) T" +
                    $"\r\n    LEFT JOIN VeriGirisleri V " +
                    $"\r\n        ON V.SicilNo = S.SicilNo AND V.Tarih = T.Tarih" +
                    $"\r\n    WHERE " +
                    $"\r\n        S.Firma = @Firma AND " +
                    $"\r\n        S.Isyeri = @Isyeri AND " +
                    $"\r\n        S.IseGirisTarihi <= T.Tarih AND " +
                    $"\r\n        (S.IstenCikisTarihi IS NULL OR S.IstenCikisTarihi >= T.Tarih)" +
                    $"\r\n) AS SourceTable" +
                    $"\r\nPIVOT (" +
                    $"\r\n    MAX(CalismaTipi)" +
                    $"\r\n    FOR Tarih IN (' + @cols + ')" +
                    $"\r\n) AS P" +
                    $"\r\nINNER JOIN Siciller S ON S.SicilNo = P.SicilNo" +
                    $"\r\nORDER BY [Adı Soyadı];\r\n';" +
                    $"\r\nEXEC sp_executesql @sql, " +
                    $"\r\n    N'@Baslangic DATE, @Bitis DATE, @Firma INT, @Isyeri INT', " +
                    $"\r\n    @Baslangic = @Baslangic, " +
                    $"\r\n    @Bitis = @Bitis, " +
                    $"\r\n    @Firma = @Firma, " +
                    $"\r\n    @Isyeri = @Isyeri");
            }
            else if (secilenRapor == "Sicil Bazlı Puantaj Verisi(Tarihe Göre Sıralı)")
            {
                raporSonucu = dbM.ExecuteDataTable($"DECLARE @FirmaId INT = {secilenfirmaId};" +
                    $"\r\nDECLARE @IsyeriId INT = {secilenisyeriId};" +
                    $"\r\nDECLARE @Baslangic DATE = '{raporBaslangic}';" +
                    $"\r\nDECLARE @Bitis DATE = '{raporBitis}';" +
                    $"\r\nSELECT " +
                    $"\r\n    S.SicilNo AS [Sicil No]," +
                    $"\r\n    S.Ad," +
                    $"\r\n    S.Soyad," +
                    $"\r\n    S.Firma," +
                    $"\r\n    S.Isyeri AS [İşyeri]," +
                    $"\r\n    V.Tarih," +
                    $"\r\n    V.CalismaTipi AS [Çalışma Tipi]," +
                    $"\r\n    V.Saat" +
                    $"\r\nFROM Siciller S" +
                    $"\r\nLEFT JOIN VeriGirisleri V " +
                    $"\r\n    ON S.SicilNo = V.SicilNo " +
                    $"\r\n    AND V.Tarih BETWEEN @Baslangic AND @Bitis" +
                    $"\r\nWHERE " +
                    $"\r\n    S.Firma = @FirmaId " +
                    $"\r\n    AND S.Isyeri = @IsyeriId" +
                    $"\r\n    AND S.IseGirisTarihi <= @Bitis" +
                    $"\r\n    AND (S.IstenCikisTarihi IS NULL OR S.IstenCikisTarihi >= @Baslangic)" +
                    $"\r\nORDER BY S.SicilNo, V.Tarih");
            }
            else if (secilenRapor == "Sicil Bazlı Boş Puantaj Verisi")
            {
                raporSonucu = dbM.ExecuteDataTable($"DECLARE @Baslangic DATE = '{raporBaslangic}';" +
                    $"\r\nDECLARE @Bitis DATE = '{raporBitis}';" +
                    $"\r\nDECLARE @FirmaId INT = {secilenfirmaId};" +
                    $"\r\nDECLARE @IsyeriId INT = {secilenisyeriId};" +
                    $"\r\nWITH Takvim AS (" +
                    $"\r\n    SELECT DATEADD(DAY, number, @Baslangic) AS Tarih" +
                    $"\r\n    FROM master..spt_values" +
                    $"\r\n    WHERE type = 'P' AND number <= DATEDIFF(DAY, @Baslangic, @Bitis)" +
                    $"\r\n)," +
                    $"\r\nPersonelTakvim AS (" +
                    $"\r\n    SELECT " +
                    $"\r\n        S.SicilNo," +
                    $"\r\n        S.Ad," +
                    $"\r\n        S.Soyad," +
                    $"\r\n        S.Firma," +
                    $"\r\n        S.Isyeri," +
                    $"\r\n        T.Tarih" +
                    $"\r\n    FROM Siciller S" +
                    $"\r\n    CROSS JOIN Takvim T" +
                    $"\r\n    WHERE " +
                    $"\r\n        S.Firma = @FirmaId" +
                    $"\r\n        AND S.Isyeri = @IsyeriId" +
                    $"\r\n        AND S.IseGirisTarihi <= T.Tarih" +
                    $"\r\n        AND (S.IstenCikisTarihi IS NULL OR S.IstenCikisTarihi >= T.Tarih)" +
                    $"\r\n)" +
                    $"\r\nSELECT " +
                    $"\r\n    PT.Firma," +
                    $"\r\n    PT.Isyeri AS [İşyeri]," +
                    $"\r\n    PT.SicilNo AS [Sicil No]," +
                    $"\r\n    PT.Ad," +
                    $"\r\n    PT.Soyad," +
                    $"\r\n    PT.Tarih," +
                    $"\r\n    ISNULL(VG.CalismaTipi, 'BOŞ') AS [Çalışma Tipi]," +
                    $"\r\n    ISNULL(CAST(VG.Saat AS VARCHAR), 'BOŞ') AS Saat" +
                    $"\r\nFROM PersonelTakvim PT" +
                    $"\r\nLEFT JOIN VeriGirisleri VG " +
                    $"\r\n    ON PT.SicilNo = VG.SicilNo " +
                    $"\r\n    AND VG.Tarih = PT.Tarih" +
                    $"\r\nWHERE VG.SicilNo IS NULL" +
                    $"\r\nORDER BY PT.SicilNo, PT.Tarih");
            }
            else if (secilenRapor == "Tahakkuk Raporu")
            {
                DataTable tahakkukTablo = new DataTable();
                tahakkukTablo.Columns.Add("Firma");
                tahakkukTablo.Columns.Add("İşyeri");
                tahakkukTablo.Columns.Add("Sicil No");
                tahakkukTablo.Columns.Add("Ad");
                tahakkukTablo.Columns.Add("Soyad");
                tahakkukTablo.Columns.Add("Girilen Veri Sayısı");
                tahakkukTablo.Columns.Add("Normal Gün(NG)");
                tahakkukTablo.Columns.Add("Hafta Tatili(HT)");
                tahakkukTablo.Columns.Add("Resmi Tatil(RT)");
                tahakkukTablo.Columns.Add("Ücretli İzinler");
                tahakkukTablo.Columns.Add("Ücretsiz İzinler");
                tahakkukTablo.Columns.Add("RAPOR(Gün)");
                tahakkukTablo.Columns.Add("Net Çalışma Günü");

                DataTable sicillerTablosu = dbM.ExecuteDataTable($"SELECT * FROM Siciller " +
                    $"WHERE Firma = {secilenfirmaId} " +
                    $"AND Isyeri = {secilenisyeriId} " +
                    $"AND IseGirisTarihi <= '{raporBitis}' " +
                    $"AND (IstenCikisTarihi IS NULL OR IstenCikisTarihi >= '{raporBaslangic}')");
                sicillerTablosu.Columns.Remove("TCKimlikNo");

                DataTable calismaSaatleriTablosu = dbM.ExecuteDataTable($"SELECT V.SicilNo," +
                    $"V.Ad," +
                    $"V.Soyad," +
                    $"V.Tarih," +
                    $"V.CalismaTipi," +
                    $"V.Saat FROM VeriGirisleri AS V " +
                    $"INNER JOIN Siciller AS S ON V.SicilNo = S.SicilNo " +
                    $"WHERE V.Tarih BETWEEN '{raporBaslangic}' AND '{raporBitis}' " +
                    $"AND S.Firma = {secilenfirmaId} " +
                    $"AND S.Isyeri = {secilenisyeriId} " +
                    $"AND S.IseGirisTarihi <= '{raporBitis}' " +
                    $"AND (S.IstenCikisTarihi IS NULL OR S.IstenCikisTarihi >= '{raporBaslangic}')");

                var toplamSaatler = calismaSaatleriTablosu.AsEnumerable()
         .GroupBy(x => new
         {
             SicilNo = x["SicilNo"].ToString(),
             Ad = x["Ad"].ToString(),
             Soyad = x["Soyad"].ToString(),
             CalismaTipi = x["CalismaTipi"].ToString()
         })
         .Select(grp => new
         {
             SicilNo = grp.Key.SicilNo,
             Ad = grp.Key.Ad,
             Soyad = grp.Key.Soyad,
             CalismaTipi = grp.Key.CalismaTipi,
             ToplamSaat = grp.Sum(x =>
             {
                 decimal saat;
                 string saatStr = x["Saat"].ToString().Replace(",", ".");
                 if (decimal.TryParse(saatStr, NumberStyles.Any, CultureInfo.InvariantCulture, out saat))
                 {
                     if (saat > 1000) saat /= 100;
                     return saat;
                 }
                 return 0;
             }),
             GunSayisi = grp.Select(x => x["Tarih"].ToString()).Distinct().Count()
         }).ToList();

                foreach (DataRow row in sicillerTablosu.Rows)
                {
                    DataRow newRow = tahakkukTablo.NewRow();
                    newRow["Firma"] = row["Firma"];
                    newRow["İşyeri"] = row["Isyeri"];
                    newRow["Sicil No"] = row["SicilNo"];
                    newRow["Ad"] = row["Ad"];
                    newRow["Soyad"] = row["Soyad"];
                    newRow["Girilen Veri Sayısı"] = calismaSaatleriTablosu.AsEnumerable()
    .Where(x => x["SicilNo"].ToString() == row["SicilNo"].ToString())
    .Select(x => Convert.ToDateTime(x["Tarih"]).Date)
    .Distinct()
    .Count();

                    var kisiSaatleri = toplamSaatler.Where(x => x.SicilNo == row["SicilNo"].ToString());
                    var gunGruplari = kisiSaatleri.ToDictionary(x => x.CalismaTipi, x => x.GunSayisi);

                    #region GÜN BAZINDA KİŞİNİN VERİLERİ
                    int ngGun = gunGruplari.ContainsKey("NG") ? gunGruplari["NG"] : 0;
                    int fm1Gun = gunGruplari.ContainsKey("FM1") ? gunGruplari["FM1"] : 0;
                    int uiGun = gunGruplari.ContainsKey("Üİ") ? gunGruplari["Üİ"] : 0;
                    int rGun = gunGruplari.ContainsKey("R") ? gunGruplari["R"] : 0;
                    int htGun = gunGruplari.ContainsKey("HT") ? gunGruplari["HT"] : 0;
                    int htmGun = gunGruplari.ContainsKey("HTM") ? gunGruplari["HTM"] : 0;
                    int yiGun = gunGruplari.ContainsKey("Yİ") ? gunGruplari["Yİ"] : 0;
                    int rtGun = gunGruplari.ContainsKey("RT") ? gunGruplari["RT"] : 0;
                    int eiGun = gunGruplari.ContainsKey("Eİ") ? gunGruplari["Eİ"] : 0;
                    int oiGun = gunGruplari.ContainsKey("Öİ") ? gunGruplari["Öİ"] : 0;
                    int diGun = gunGruplari.ContainsKey("Dİ") ? gunGruplari["Dİ"] : 0;
                    int dGun = gunGruplari.ContainsKey("D") ? gunGruplari["D"] : 0;
                    int bGun = gunGruplari.ContainsKey("B") ? gunGruplari["B"] : 0;
                    int bbGun = gunGruplari.ContainsKey("BB") ? gunGruplari["BB"] : 0;
                    int bbfGun = gunGruplari.ContainsKey("BBF") ? gunGruplari["BBF"] : 0;
                    int aGun = gunGruplari.ContainsKey("A") ? gunGruplari["A"] : 0;
                    int aaGun = gunGruplari.ContainsKey("AA") ? gunGruplari["AA"] : 0;
                    int aafGun = gunGruplari.ContainsKey("AAF") ? gunGruplari["AAF"] : 0;
                    int rrGun = gunGruplari.ContainsKey("RR") ? gunGruplari["RR"] : 0;
                    #endregion

                    #region Hafta Tatili(HT) SÜTUNU
                    int haftaTatiliGun = 0;
                    haftaTatiliGun = htGun;
                    newRow["Hafta Tatili(HT)"] = haftaTatiliGun;
                    #endregion

                    #region Resmi Tatil(RT) SÜTUNU
                    int resmiTatilGun = 0;
                    resmiTatilGun = rtGun + bGun + bbGun + bbfGun + aGun + htmGun + aaGun + aafGun;
                    newRow["Resmi Tatil(RT)"] = resmiTatilGun;
                    #endregion

                    #region Ücretli İzin(Gün) SÜTUNU
                    int ucretliIzinGun = 0;
                    ucretliIzinGun = eiGun + oiGun + yiGun + diGun;
                    newRow["Ücretli İzinler"] = ucretliIzinGun;
                    #endregion

                    #region Ücretsiz İzin(Saat) SÜTUNU
                    decimal ucretsizIzinGun = 0;
                    ucretsizIzinGun = uiGun + dGun;
                    newRow["Ücretsiz İzinler"] = ucretsizIzinGun;
                    #endregion

                    #region NORMAL(Saat) ve RAPOR(Gün) HESAPLAMA
                    string sicilNo = row["SicilNo"].ToString();
                    List<DateTime> raporTarihleri = new List<DateTime>();

                    foreach (DataRow rRow in calismaSaatleriTablosu.AsEnumerable().OrderBy(x => x.Field<DateTime>("Tarih")))
                    {
                        if (rRow["SicilNo"].ToString() == sicilNo && rRow["CalismaTipi"].ToString() == "R")
                        {
                            if (DateTime.TryParse(rRow["Tarih"].ToString(), out DateTime tarih))
                            {
                                raporTarihleri.Add(tarih);
                            }
                        }
                    }

                    var sonuc = veriIslemFormuReference.RaporGunVeNGyeYazilacakGunHesapla(raporTarihleri);
                    int raporluGun = sonuc.raporGunSayisi;
                    int raporKaynakliNgGun = sonuc.ngGunSayisi;
                    int finalRaporGunSayisi = raporluGun + rrGun;
                    newRow["RAPOR(Gün)"] = finalRaporGunSayisi;

                    int normalGun = ngGun + fm1Gun + raporKaynakliNgGun;
                    newRow["Normal Gün(NG)"] = normalGun;
                    newRow["Net Çalışma Günü"] = Convert.ToInt32(newRow["Girilen Veri Sayısı"]) - (Convert.ToInt32(newRow["RAPOR(Gün)"]) + Convert.ToInt32(newRow["Ücretsiz İzinler"]));
                    tahakkukTablo.Rows.Add(newRow);
                    #endregion
                }
                raporSonucu = tahakkukTablo;
            }
            dgRaporlar.DataSource = raporSonucu;
        }
        #endregion

        #region Raporlar Combobox'ında Seçenek Değişince Olanlar
        private void raporlarBox_SelectedIndexChanged(object sender, EventArgs e)
        {
            secilenRapor = raporlarBox.SelectedItem.ToString();
        }
        #endregion

        #region PDF'ye Aktarma Butonu
        private void convertToPDF_Click(object sender, EventArgs e)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Filter = "PDF Dosyası | *.pdf";
            saveFileDialog.Title = "PDF Dosyasını Kaydet";
            saveFileDialog.FileName = $"{secilenRapor}({DateTime.Now.ToString("dd.MM.yyyy")}).pdf";
            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                DataTable dt = ((DataTable)dgRaporlar.DataSource);
                ExportToPdf(dt, saveFileDialog.FileName);
            }
        }
        #endregion

        #region Excel'e Aktarma Butonu
        private void convertToExcel_Click(object sender, EventArgs e)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Filter = "Excel Dosyası | *.xlsx";
            saveFileDialog.Title = "Excel Dosyasını Kaydet";
            saveFileDialog.FileName = $"{secilenRapor}({DateTime.Now.ToString("dd.MM.yyyy")}).xlsx";
            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                DataTable dt = ((DataTable)dgRaporlar.DataSource);
                ExportToExcel(dt, saveFileDialog.FileName);
            }
        }
        #endregion

        #region Excel Dönüştürme Metodu
        private void ExportToExcel(DataTable dt, string filePath)
        {
            try
            {
                ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
                using (var package = new ExcelPackage())
                {
                    var worksheet = package.Workbook.Worksheets.Add("Rapor");
                    worksheet.Cells["A1"].LoadFromDataTable(dt, true);
                    int toplamSutun = dt.Columns.Count;
                    int toplamSatir = dt.Rows.Count + 1;
                    using (var range = worksheet.Cells[1, 1, 1, toplamSutun])
                    {
                        range.Style.Font.Bold = true;
                        range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                        range.Style.Fill.BackgroundColor.SetColor(Color.LightGray);
                        range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                        range.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                        range.Style.Border.BorderAround(ExcelBorderStyle.Thin);
                    }
                    using (var range = worksheet.Cells[1, 1, toplamSatir, toplamSutun])
                    {
                        range.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                        range.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                        range.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                        range.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                        range.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                    }
                    for (int i = 2; i <= toplamSatir; i++)
                    {
                        if (i % 2 == 0)
                        {
                            using (var row = worksheet.Cells[i, 1, i, toplamSutun])
                            {
                                row.Style.Fill.PatternType = ExcelFillStyle.Solid;
                                row.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(240, 240, 240));
                            }
                        }
                    }
                    worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();
                    for (int col = 1; col <= toplamSutun; col++)
                    {
                        bool tumuSayi = true;
                        foreach (DataRow row in dt.Rows)
                        {
                            if (!decimal.TryParse(row[col - 1]?.ToString(), out _))
                            {
                                tumuSayi = false;
                                break;
                            }
                        }
                        if (tumuSayi)
                            worksheet.Column(col).Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                    }
                    package.SaveAs(new FileInfo(filePath));
                }
                MessageBox.Show("Excel başarıyla oluşturuldu!", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        #endregion

        #region PDF Dönüştürme Metodu  
        private void ExportToPdf(DataTable dt, string filePath)
        {
            string formatlanmisBaslangic = DateTime.Parse(raporBaslangic).ToString("dd.MM.yyyy");
            string formatlanmisBitis = DateTime.Parse(raporBitis).ToString("dd.MM.yyyy");
            try
            {
                using (PdfWriter writer = new PdfWriter(filePath))
                {
                    using (PdfDocument pdf = new PdfDocument(writer))
                    {
                        Document document = new Document(pdf);
                        string fontPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Fonts), "arial.ttf");
                        if (!File.Exists(fontPath))
                        {
                            MessageBox.Show("Font dosyası bulunamadı: " + fontPath);
                            return;
                        }
                        PdfFont turkceFont = PdfFontFactory.CreateFont(fontPath, PdfEncodings.IDENTITY_H, EmbeddingStrategy.PREFER_EMBEDDED);
                        PdfFont boldFont = PdfFontFactory.CreateFont(fontPath, PdfEncodings.IDENTITY_H, EmbeddingStrategy.PREFER_EMBEDDED);
                        Paragraph header = new Paragraph($"{secilenRapor} ({formatlanmisBaslangic} - {formatlanmisBitis})")
                            .SetTextAlignment(TextAlignment.CENTER)
                            .SetFont(boldFont)
                            .SetFontSize(18)
                            .SetMarginBottom(20);
                        document.Add(header);
                        Table table = new Table(UnitValue.CreatePercentArray(dt.Columns.Count)).UseAllAvailableWidth();
                        foreach (DataColumn column in dt.Columns)
                        {
                            Cell headerCell = new Cell().Add(new Paragraph(column.ColumnName).SetFont(boldFont))
                                                        .SetBackgroundColor(ColorConstants.LIGHT_GRAY)
                                                        .SetTextAlignment(TextAlignment.CENTER)
                                                        .SetVerticalAlignment(VerticalAlignment.MIDDLE)
                                                        .SetBorder(new SolidBorder(ColorConstants.BLACK, 0.5f))
                                                        .SetPadding(5);
                            table.AddHeaderCell(headerCell);
                        }
                        bool altSatirGri = false;
                        foreach (DataRow row in dt.Rows)
                        {
                            foreach (DataColumn column in dt.Columns)
                            {
                                string cellValue = row[column]?.ToString() ?? "";
                                Cell cell = new Cell().Add(new Paragraph(cellValue).SetFont(turkceFont).SetFontSize(10))
                                                      .SetTextAlignment(TextAlignment.LEFT)
                                                      .SetVerticalAlignment(VerticalAlignment.MIDDLE)
                                                      .SetPadding(5)
                                                      .SetBorder(new SolidBorder(ColorConstants.BLACK, 0.25f));
                                if (altSatirGri)
                                    cell.SetBackgroundColor(new DeviceRgb(240, 240, 240));
                                table.AddCell(cell);
                            }
                            altSatirGri = !altSatirGri;
                        }
                        document.Add(table);
                        document.Close();
                    }
                }
                MessageBox.Show("PDF başarıyla oluşturuldu!", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        #endregion
    }
}
