using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Configuration;
using LicenseContext = OfficeOpenXml.LicenseContext;

using LogoPuantageOperator.DataAccess;
using LogoPuantageOperator.Models;
using LogoPuantageOperator.Utilities;

namespace LogoPuantageOperator.Forms
{
    public partial class veriIslemeFormu : Form
    {
        #region Başlangıçta Tanımlananlar
        private List<int> seciliGunler = new List<int>();
        private int seciliGun = 0, mevcutAy = DateTime.Now.Month, mevcutYil = DateTime.Now.Year, aktifKullaniciId, ayIciBaslangicGunu, ayIciBitisGunu;
        private string separatedAd, separatedSoyad, aktifKullanici;
        DBManager db;
        private Button selectedButton = null;
        private TextBox selectedTextBox = null;
        private Dictionary<string, string> sabitDegerTextBoxlari = new Dictionary<string, string>()
        {
            {"normalGunBox","7.5" },
            {"haftaTatiliBox","7.5" },
            {"raporluBox","7.5" },
            {"resmiTatilBox","7.5" },
            {"yillikIzinBox","7.5" },
            {"evlilikIzinBox","7.5" },
            {"olumIzinBox","7.5"},
            {"dogumIzinBox","7.5" },
            {"bayramTatiliBox","7.5" },
            {"arifeTatiliBox","7.5" },
            {"arifeMesaiBox","3.75"},
            {"devamsizlikBox","7.5" },
            {"ucretsizIzinBox","7.5" },
            {"odemesizRaporluBox","7.5" },
            {"bayramMesaiBox","7.5" }
        };
        private Dictionary<string, string> calismaTipiToTextBox = new Dictionary<string, string>()
        {
            { "NG", "normalGunBox" },
            { "FM1", "fazlaMesaiBox" },
            { "Üİ", "ucretsizIzinBox" },
            { "R", "raporluBox" },
            { "HT", "haftaTatiliBox" },
            { "HTM", "haftaTatiliMesaiBox" },
            { "RT", "resmiTatilBox" },
            { "Yİ", "yillikIzinBox" },
            { "Eİ", "evlilikIzinBox" },
            { "Öİ", "olumIzinBox" },
            { "Dİ", "dogumIzinBox" },
            { "D", "devamsizlikBox" },
            { "B", "bayramTatiliBox" },
            { "BB", "bayramMesaiBox" },
            { "BBF", "bayramFazlaMesaiBox" },
            { "A", "arifeTatiliBox" },
            { "AA", "arifeMesaiBox" },
            { "AAF", "arifeFazlaMesaiBox" },
            { "RR","odemesizRaporluBox" }
        };
        private bool cikisLoguAtildi = false;
        private DateTime aktifPersonelIseGirisTarihi, iseGirisTarihi;
        private DataTable sicillerTablosu, calismaSaatleriTablosu;
        Panel panelLejant = new Panel(), panelKisaKod = new Panel();
        #endregion

        #region Veri İşleme Formu Nesnesi Oluşturulduğunda Olanlar
        public veriIslemeFormu(int kullaniciId, string kullaniciAdi)
        {
            InitializeComponent();
            this.KeyPreview = true;
            this.KeyDown += veriIslemeFormu_KeyDown;
            ButonlariBagla();
            GunSayisiniKontrolEt();
            StilVerDataGridView(dgVeriler);
            aktifKullanici = kullaniciAdi;
            aktifKullaniciId = kullaniciId;
            radioRaporOlusturmaModu.Enabled = true;
            panelLejant.Visible = false;
            panelLejant.AutoScroll = true;
            panelLejant.BackColor = Color.LightYellow;
            panelKisaKod.Visible = false;
            panelKisaKod.AutoScroll = true;
            panelKisaKod.BackColor = Color.LightYellow;
            VeriDurumuGoster();
        }
        #endregion

        #region Veri İşleme Formu İlk Yüklendiğinde Yapılanlar
        private void veriIslemeFormu_Load(object sender, EventArgs e)
        {
            #region Lejant Paneli
            panelLejant.Name = "panelLejant";
            panelLejant.Visible = false;
            panelLejant.Size = new Size(300, 370);
            panelLejant.BackColor = Color.LightBlue;
            panelLejant.BorderStyle = BorderStyle.FixedSingle;
            panelLejant.AutoScroll = true;
            panelLejant.Location = new Point(btnLejantGoster.Left, btnLejantGoster.Bottom + 5);
            Controls.Add(panelLejant);
            var renkler = new (Color Renk, string Aciklama)[]
            {
              (Color.LightGray, "Buton pasif"),
              (Color.FromArgb(146, 164, 252), "Buton aktif"),
              (Color.White, "Veri yok"),
              (Color.FromArgb(252, 213, 180), "NG"),
              (Color.FromArgb(97, 104, 154), "HT"),
              (Color.Red, "R, Üİ, D"),
              (Color.Yellow, "Yİ, Eİ, Öİ, Dİ"),
              (Color.Green, "BB, BBF, AA, AAF, HTM"),
              (Color.FromArgb(170, 160, 218), "B, A, RT"),
              (Color.Orange, "FM1")
            };
            int y = 5;
            foreach (var (renk, aciklama) in renkler)
            {
                var pb = new PictureBox
                {
                    BackColor = renk,
                    Size = new Size(25, 25),
                    Location = new Point(10, y)
                };
                var lbl = new Label
                {
                    Text = aciklama,
                    Location = new Point(40, y + 5),
                    AutoSize = true,
                    Font = new Font(FontFamily.GenericSansSerif, 9)
                };
                panelLejant.Controls.Add(pb);
                panelLejant.Controls.Add(lbl);
                y += 30;
            }
            #endregion

            #region Kısa Kod Paneli
            panelKisaKod.Name = "panelKisaKod";
            panelKisaKod.Visible = false;
            panelKisaKod.Size = new Size(300, 370);
            panelKisaKod.BackColor = Color.LightBlue;
            panelKisaKod.BorderStyle = BorderStyle.FixedSingle;
            panelKisaKod.AutoScroll = true;
            panelKisaKod.Location = new Point(btnKodlariGoster.Left, btnKodlariGoster.Bottom + 5);
            Controls.Add(panelKisaKod);
            var kodlar = new string[]
            {
              "NG: Normal Çalışma Günü",
              "HT: Hafta Tatili (İzinli)",
              "HTM: Hafta Tatili Mesaisi",
              "Üİ: Ücretsiz İzin",
              "R: Rapor",
              "FM1: Fazla Mesai 1",
              "RT: Resmi Tatil",
              "Yİ: Yıllık İzin",
              "Eİ: Evlilik İzni",
              "Öİ: Ölüm İzni",
              "Dİ: Doğum İzni",
              "D: Devamsız",
              "B: Bayram Tatili",
              "BB: Bayram Mesaisi(7,5 saat veya daha az çalışma)",
              "BBF: Bayram Fazla Mesaisi(7,5 saatten fazla çalışma)",
              "A: Arife Çalışması",
              "AA: Arife Mesaisi",
              "AAF: Arife Fazla Mesaisi"
            };
            int ky = 5;
            foreach (var item in kodlar)
            {
                var lbl = new Label
                {
                    Text = item,
                    AutoSize = true,
                    Font = new Font(FontFamily.GenericSansSerif, 9),
                    Location = new Point(10, ky)
                };
                panelKisaKod.Controls.Add(lbl);
                ky += 25;
            }
            #endregion

            this.BackColor = Color.FromArgb(234, 239, 245);
            selectedButton = null;
            firmaBox.DataSource = firmaBoxDoldur();
            firmaBox.DisplayMember = "FirmaIsim";
            firmaBox.ValueMember = "FirmaId";

            if (aktifKullanici == "BERİL ÖZTÜRK" || aktifKullanici == "MERVAN DEMİR" || aktifKullanici == "ADMIN" || aktifKullanici == "MAHMUT ERKUŞ")
            {
                labelEkKayitGunu.Visible = true;
                ekKayitGunuBox.Visible = true;
                btnEkKayitAyarla.Visible = true;
                btnSicilGuncelle.Visible = true;
            }
            else
            {
                labelEkKayitGunu.Visible = false;
                ekKayitGunuBox.Visible = false;
                btnEkKayitAyarla.Visible = false;
                btnSicilGuncelle.Visible = false;
            }

            ekKayitGunuBox.Text = EkKayitGunDegeriniGetir().ToString();

            foreach (Control ctrl in TumTextBoxlariBul(this))
            {
                if (ctrl is TextBox txt)
                {
                    txt.GotFocus += TextBox_Focused;
                }
            }

            for (int i = 1; i <= 31; i++)
            {
                Button btn = Controls.Find("gun" + i, true).FirstOrDefault() as Button;
                if (btn != null)
                {
                    btn.Click += ButonTiklandi;
                }
            }

            foreach (TextBox txt in TumTextBoxlariBul(this))
            {
                txt.Leave += TextBox_Leave;
            }

            AySecimleriniYukle();

            ayIciBaslangicGunu = AyiciBaslangicGunGetir();
            ayIciBitisGunu = AyiciBitisGunGetir();

            baslangicGunBox.Value = ayIciBaslangicGunu;
            bitisGunBox.Value = ayIciBitisGunu;

            GunButonlariAyIcineGoreSinirla();
            if (aktifKullanici == "BERİL ÖZTÜRK" || aktifKullanici == "MERVAN DEMİR" || aktifKullanici == "ADMIN")
            {
                ayiSinirlamaButonu.Visible = true;
                baslangicGunBox.Visible = true;
                bitisGunBox.Visible = true;
            }
            else
            {
                ayiSinirlamaButonu.Visible = false;
                baslangicGunBox.Visible = false;
                bitisGunBox.Visible = false;
            }
        }
        #endregion

        #region Kaydet Butonu Kısayolu(F2 ile Kaydetme)
        private void veriIslemeFormu_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                kaydetButonu.PerformClick();
            }
        }
        #endregion

        #region Gün Butonlarının Oluşma Metodu
        private void ButonlariBagla()
        {
            for (int i = 1; i <= 31; i++)
            {
                Button btn = this.Controls.Find("gun" + i, true)[0] as Button;
                if (btn != null)
                {
                    btn.Click += GunButonu_Click;
                }
            }
        }
        #endregion

        #region Gün Sayısı Kontrol Eden Metot
        private void GunSayisiniKontrolEt()
        {
            int gunSayisi = DateTime.DaysInMonth(mevcutYil, mevcutAy);

            for (int i = 29; i <= 31; i++)
            {
                Button btn = this.Controls.Find("gun" + i, true)[0] as Button;
                if (btn != null)
                {
                    btn.Enabled = i <= gunSayisi;
                }
            }
        }
        #endregion

        #region Gün İsmini Ekrana Yazan Metot
        private void GunButonu_Click(object sender, EventArgs e)
        {
            Button tiklananButon = sender as Button;

            if (tiklananButon != null)
            {
                seciliGun = int.Parse(tiklananButon.Text);
                DateTime seciliTarih = new DateTime(mevcutYil, mevcutAy, seciliGun);
                string gunAdi = seciliTarih.ToString("dddd", new CultureInfo("tr-TR")).ToUpper();
                labelGun.Text = $"{gunAdi}/{new DateTime(mevcutYil, mevcutAy, seciliGun).ToString("MMMM", new CultureInfo("tr-TR")).ToUpper()} {mevcutYil}";
            }
        }
        #endregion

        #region Ad Soyad Seçimi Değiştiğinde Olanlar
        private void adSoyadBox_SelectedIndexChanged(object sender, EventArgs e)
        {
            adSoyadBox.Text = adSoyadBox.SelectedItem.ToString();
            DataRowView secilenItem = adSoyadBox.SelectedItem as DataRowView;

            if (secilenItem != null)
            {
                sicilNoLabel.Text = secilenItem["Sicil No"].ToString();
                string sicilNo = secilenItem["Sicil No"].ToString();
                db = new DBManager();
                db.OpenConnection();
                SqlCommand cmd = new SqlCommand("SELECT IseGirisTarihi FROM Siciller WHERE SicilNo = @SicilNo", db.GetConnection());
                cmd.Parameters.AddWithValue("@SicilNo", sicilNo);
                object result = cmd.ExecuteScalar();
                db.CloseConnection();
                if (result != DBNull.Value && DateTime.TryParse(result.ToString(), out DateTime girisTarihi))
                {
                    iseGirisTarihi = girisTarihi;
                    aktifPersonelIseGirisTarihi = girisTarihi;
                }
                else
                {
                    iseGirisTarihi = DateTime.MinValue;
                    aktifPersonelIseGirisTarihi = DateTime.MinValue;
                }
            }
            ButonRenkleriGuncelle();
            VerileriYukle();
            VeriDurumuGoster();
            IseGirisTarihiIcinButonlariKisitla();
            GunButonlariAyIcineGoreSinirla();
        }
        #endregion

        #region Gün Butonu Renklerini Veriye Göre Güncelleyen Metot          
        private void ButonRenkleriGuncelle()
        {
            if (adSoyadBox.SelectedItem == null) return;
            db = new DBManager();
            db.OpenConnection();
            int gunSayisi = DateTime.DaysInMonth(mevcutYil, mevcutAy);
            for (int i = 1; i <= 31; i++)
            {
                Button btn = Controls.Find("gun" + i, true).FirstOrDefault() as Button;
                if (btn == null) continue;
                if (i > gunSayisi)
                {
                    btn.Enabled = false;
                    btn.Visible = true;
                    btn.BackColor = Color.Gray;
                    continue;
                }
                btn.Visible = true;
                DateTime tarih = new DateTime(mevcutYil, mevcutAy, i);

                string query = "SELECT CalismaTipi FROM VeriGirisleri WHERE SicilNo = @SicilNo AND CONVERT(date, Tarih) = @Tarih";
                SqlCommand cmd = new SqlCommand(query, db.GetConnection());
                cmd.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
                cmd.Parameters.AddWithValue("@Tarih", tarih);

                List<string> calismaTipleri = new List<string>();
                SqlDataReader reader = cmd.ExecuteReader();

                while (reader.Read())
                {
                    calismaTipleri.Add(reader["CalismaTipi"].ToString());
                }
                reader.Close();

                Color renk = Color.White;
                if (calismaTipleri.Contains("R") || calismaTipleri.Contains("Üİ") || calismaTipleri.Contains("D") || calismaTipleri.Contains("RR"))
                    renk = Color.Red;
                else if (calismaTipleri.Contains("Yİ") || calismaTipleri.Contains("Eİ") || calismaTipleri.Contains("Öİ") || calismaTipleri.Contains("Dİ"))
                    renk = Color.Yellow;
                else if (calismaTipleri.Contains("BB") || calismaTipleri.Contains("BBF") || calismaTipleri.Contains("AA") || calismaTipleri.Contains("AAF") || calismaTipleri.Contains("HTM"))
                    renk = Color.Green;
                else if (calismaTipleri.Contains("B") || calismaTipleri.Contains("A") || calismaTipleri.Contains("RT"))
                    renk = Color.FromArgb(170, 160, 218);
                else if (calismaTipleri.Contains("FM1"))
                    renk = Color.Orange;
                else if (calismaTipleri.Contains("HT"))
                    renk = Color.FromArgb(97, 104, 154);
                else if (calismaTipleri.Contains("NG"))
                    renk = Color.FromArgb(252, 213, 180);
                else if (calismaTipleri.Count > 0)
                    renk = Color.Blue;
                btn.BackColor = renk;
            }
            db.CloseConnection();
            if (selectedButton != null)
            {
                selectedButton.BackColor = Color.FromArgb(146, 164, 252);
            }
        }
        #endregion

        #region Kaydet Butonuna Tıklandığında Olanlar
        private void kaydetButonu_Click(object sender, EventArgs e)
        {
            db = new DBManager();
            string tcKimlikNo = "";

            using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("SELECT TcKimlikNo FROM Siciller WHERE SicilNo = @SicilNo", conn);
                cmd.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
                object result = cmd.ExecuteScalar();
                tcKimlikNo = result?.ToString();
            }

            if (string.IsNullOrEmpty(tcKimlikNo))
            {
                MessageBox.Show("Seçilen personelin TC Kimlik No'su bulunamadı!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int mevcutGunSayisi = 0;
            int ayinGunSayisi = DateTime.DaysInMonth(mevcutYil, mevcutAy);

            using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand(@"
            SELECT COUNT(*) FROM VeriGirisleri VG
            INNER JOIN Siciller S ON VG.SicilNo = S.SicilNo
            WHERE S.TcKimlikNo = @TcKimlikNo
            AND MONTH(VG.Tarih) = @Ay AND YEAR(VG.Tarih) = @Yil", conn);
                cmd.Parameters.AddWithValue("@TcKimlikNo", tcKimlikNo);
                cmd.Parameters.AddWithValue("@Ay", mevcutAy);
                cmd.Parameters.AddWithValue("@Yil", mevcutYil);
                mevcutGunSayisi = (int)cmd.ExecuteScalar();
            }
            #region ÇOKLU MOD
            if (radioCokluSecimModu.Checked)
            {
                if (seciliGunler.Count == 0)
                {
                    MessageBox.Show("Lütfen en az bir gün seçin.", "Uyarı");
                    return;
                }

                var aktifTextBox = TumTextBoxlariBul(this)
                    .FirstOrDefault(tb => !string.IsNullOrWhiteSpace(tb.Text) && calismaTipiToTextBox.ContainsValue(tb.Name));


                if (aktifTextBox != null && aktifTextBox.Name == "bayramMesaiBox")
                {
                    if (decimal.TryParse(aktifTextBox.Text.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, out decimal bbDegeri))
                    {
                        if (bbDegeri > 7.5m)
                        {
                            MessageBox.Show("BB (Bayram Mesaisi) için en fazla 7.5 girilebilir.",
                                            "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            aktifTextBox.Text = "";
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Geçersiz sayı girdiniz.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }

                if (aktifTextBox != null && aktifTextBox.Name == "bayramFazlaMesaiBox")
                {
                    if (decimal.TryParse(aktifTextBox.Text.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, out decimal bbDegeri))
                    {
                        if (bbDegeri <= 7.5m)
                        {
                            MessageBox.Show("BBF (Bayram Fazla Mesaisi) 7.5'ten az girilemez.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            aktifTextBox.Text = "";
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Geçersiz sayı girdiniz.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }


                if (aktifTextBox == null)
                {
                    MessageBox.Show("Lütfen sadece bir çalışma tipi için değer girin.", "Uyarı");
                    return;
                }

                string calismaT = calismaTipiToTextBox.First(kv => kv.Value == aktifTextBox.Name).Key;
                string saatT = aktifTextBox.Text.Replace(",", ".");
                List<int> doluGunler = new List<int>();

                using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
                {
                    conn.Open();
                    foreach (int gun in seciliGunler)
                    {
                        DateTime tarih = new DateTime(mevcutYil, mevcutAy, gun);
                        SqlCommand checkCmd = new SqlCommand("SELECT COUNT(*) FROM VeriGirisleri WHERE SicilNo = @SicilNo AND Tarih = @Tarih", conn);
                        checkCmd.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
                        checkCmd.Parameters.AddWithValue("@Tarih", tarih);
                        int varMi = (int)checkCmd.ExecuteScalar();

                        if (varMi > 0)
                            doluGunler.Add(gun);
                    }
                }

                if (doluGunler.Count > 0)
                {
                    MessageBox.Show("Seçilen günlerden bazılarında zaten veri var!\nLütfen önce Temizle butonunu kullanın.\nVeri olan günler: " +
                                    string.Join(", ", doluGunler.Select(g => g.ToString())), "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                    foreach (int gun in seciliGunler)
                    {
                        Button btn = this.Controls.Find("gun" + gun, true).FirstOrDefault() as Button;
                        if (btn != null)
                        {
                            ButonRenginiVeriyeGoreAyarla(btn, new DateTime(mevcutYil, mevcutAy, gun));
                        }
                    }

                    seciliGunler.Clear();

                    foreach (TextBox txt in TumTextBoxlariBul(this))
                    {
                        if (calismaTipiToTextBox.ContainsValue(txt.Name))
                        {
                            txt.Clear();
                            txt.Enabled = false;
                            txt.ReadOnly = true;
                        }
                    }

                    selectedTextBox = null;
                    labelGun.Text = "";
                    return;
                }

                if (mevcutGunSayisi + seciliGunler.Count > ayinGunSayisi)
                {
                    MessageBox.Show($"Bu kişiye ait farklı işyerlerinde kayıtlar mevcuttur.\nMevcut: {mevcutGunSayisi}\nEklenmek istenen: {seciliGunler.Count}\nSınır: {ayinGunSayisi}",
                                    "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    seciliGunler.Clear();
                    labelGun.Text = "";
                    return;
                }

                string selectedText = ((DataRowView)adSoyadBox.SelectedItem)["Adı Soyadı"].ToString().Trim();
                List<string> adSoyadListesi = selectedText.Split(' ').ToList();
                separatedAd = adSoyadListesi[0];
                separatedSoyad = string.Join(" ", adSoyadListesi.Skip(1));

                db.OpenConnection();

                foreach (int gun in seciliGunler)
                {
                    DateTime tarih = new DateTime(mevcutYil, mevcutAy, gun);
                    SqlCommand insertCmd = new SqlCommand("INSERT INTO VeriGirisleri (SicilNo, Ad, Soyad, Tarih, CalismaTipi, Saat) " +
                                                          "VALUES (@SicilNo, @Ad, @Soyad, @Tarih, @CalismaTipi, @Saat)", db.GetConnection());
                    insertCmd.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
                    insertCmd.Parameters.AddWithValue("@Ad", separatedAd);
                    insertCmd.Parameters.AddWithValue("@Soyad", separatedSoyad);
                    insertCmd.Parameters.AddWithValue("@Tarih", tarih);
                    insertCmd.Parameters.AddWithValue("@CalismaTipi", calismaT);
                    insertCmd.Parameters.AddWithValue("@Saat", saatT);
                    insertCmd.ExecuteNonQuery();
                    Logger.LogKaydiEkle(aktifKullanici, $"TOPLU KAYIT - SicilNo: {sicilNoLabel.Text}, Tarih: {tarih:dd.MM.yyyy}, Tip: {calismaT}, Saat: {saatT}");
                }
                db.CloseConnection();
                VerileriYukle();
                ButonRenkleriGuncelle();
                seciliGunler.Clear();

                foreach (TextBox txt in TumTextBoxlariBul(this))
                {
                    txt.Clear();
                    txt.Enabled = false;
                    txt.ReadOnly = true;
                }

                selectedTextBox = null;
                MessageBox.Show("Toplu kayıt başarıyla yapıldı!", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                VeriDurumuGoster();
                return;
            }
            #endregion

            #region TEKLİ MOD            
            if (selectedTextBox != null && selectedTextBox.Name == "bayramMesaiBox")
            {
                if (decimal.TryParse(selectedTextBox.Text.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, out decimal bbDegeri))
                {
                    if (bbDegeri > 7.5m)
                    {
                        MessageBox.Show("BB (Bayram Mesaisi) için en fazla 7.5 girilebilir.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        selectedTextBox.Text = "";
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Geçersiz sayı girdiniz.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }


            if (selectedTextBox != null && selectedTextBox.Name == "bayramFazlaMesaiBox")
            {
                if (decimal.TryParse(selectedTextBox.Text.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, out decimal bbDegeri))
                {
                    if (bbDegeri <= 7.5m)
                    {
                        MessageBox.Show("BBF (Bayram Fazla Mesaisi) 7.5'ten az girilemez.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        selectedTextBox.Text = "";
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Geçersiz sayı girdiniz.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }



            if (selectedTextBox == null)
            {
                selectedTextBox = TumTextBoxlariBul(this)
                    .FirstOrDefault(tb => !string.IsNullOrWhiteSpace(tb.Text) && calismaTipiToTextBox.ContainsValue(tb.Name));
            }

            if (selectedTextBox == null || string.IsNullOrWhiteSpace(selectedTextBox.Text))
            {
                MessageBox.Show("Lütfen bir değer girin!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (seciliGun == 0)
            {
                MessageBox.Show("Lütfen önce bir gün seçin!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DateTime tekilTarih = new DateTime(mevcutYil, mevcutAy, seciliGun);

            if (mevcutGunSayisi + 1 > ayinGunSayisi)
            {
                MessageBox.Show($"Bu kişiye ait farklı işyerlerinde kayıtlar mevcuttur.\nMevcut: {mevcutGunSayisi}\nEklenmek istenen: 1\nSınır: {ayinGunSayisi}",
                                "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                if (selectedButton != null)
                {
                    int gun = int.Parse(selectedButton.Name.Replace("gun", ""));
                    ButonRenginiVeriyeGoreAyarla(selectedButton, new DateTime(mevcutYil, mevcutAy, gun));
                    selectedButton = null;
                }

                seciliGun = 0;
                labelGun.Text = "";

                foreach (TextBox txt in TumTextBoxlariBul(this))
                {
                    txt.Clear();
                    txt.Enabled = false;
                    txt.ReadOnly = true;
                }

                selectedTextBox = null;
                return;
            }

            using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
            {
                conn.Open();
                SqlCommand kontrol = new SqlCommand("SELECT COUNT(*) FROM VeriGirisleri WHERE SicilNo = @SicilNo AND Tarih = @Tarih", conn);
                kontrol.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
                kontrol.Parameters.AddWithValue("@Tarih", tekilTarih);
                int veriVarMi = (int)kontrol.ExecuteScalar();

                if (veriVarMi > 0)
                {
                    MessageBox.Show("Bu güne ait daha önce veri girilmiş. Lütfen önce Temizle butonunu kullanın.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                    if (selectedButton != null)
                        ButonRenginiVeriyeGoreAyarla(selectedButton, tekilTarih);

                    seciliGun = 0;
                    selectedButton = null;
                    selectedTextBox = null;

                    foreach (TextBox txt in TumTextBoxlariBul(this))
                    {
                        txt.Clear();
                        txt.Enabled = false;
                        txt.ReadOnly = true;
                    }
                    VeriDurumuGoster();
                    return;
                }
            }

            string tekilCalisma = calismaTipiToTextBox.FirstOrDefault(x => x.Value == selectedTextBox.Name).Key;
            string tekilSaat = selectedTextBox.Text.Replace(",", ".");
            string adSoyad = ((DataRowView)adSoyadBox.SelectedItem)["Adı Soyadı"].ToString().Trim();
            List<string> tekilAdSoyad = adSoyad.Split(' ').ToList();
            separatedAd = tekilAdSoyad[0];
            separatedSoyad = string.Join(" ", tekilAdSoyad.Skip(1));

            db.OpenConnection();
            SqlCommand tekilInsert = new SqlCommand("INSERT INTO VeriGirisleri (SicilNo, Ad, Soyad, Tarih, CalismaTipi, Saat) " +
                                                    "VALUES (@SicilNo, @Ad, @Soyad, @Tarih, @CalismaTipi, @Saat)", db.GetConnection());
            tekilInsert.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
            tekilInsert.Parameters.AddWithValue("@Ad", separatedAd);
            tekilInsert.Parameters.AddWithValue("@Soyad", separatedSoyad);
            tekilInsert.Parameters.AddWithValue("@Tarih", tekilTarih);
            tekilInsert.Parameters.AddWithValue("@CalismaTipi", tekilCalisma);
            tekilInsert.Parameters.AddWithValue("@Saat", tekilSaat);
            tekilInsert.ExecuteNonQuery();
            Logger.LogKaydiEkle(aktifKullanici, $"TEKİL KAYIT - SicilNo: {sicilNoLabel.Text}, Tarih: {tekilTarih:dd.MM.yyyy}, Tip: {tekilCalisma}, Saat: {tekilSaat}");
            db.CloseConnection();

            VerileriYukle();
            ButonRenkleriGuncelle();

            if (selectedButton != null)
            {
                int gun = int.Parse(selectedButton.Name.Replace("gun", ""));
                ButonRenginiVeriyeGoreAyarla(selectedButton, new DateTime(mevcutYil, mevcutAy, gun));
            }

            selectedButton = null;
            seciliGun = 0;
            labelGun.Text = "";
            selectedTextBox = null;

            foreach (TextBox txt in TumTextBoxlariBul(this))
            {
                txt.Clear();
                txt.Enabled = false;
                txt.ReadOnly = true;
            }
            MessageBox.Show("Veri başarıyla kaydedildi!", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            VeriDurumuGoster();
            #endregion
        }
        #endregion

        #region Herhangi Bir Gün Butonu Tıklandığında Olanlar       
        private void ButonTiklandi(object sender, EventArgs e)
        {
            Button tiklananButon = sender as Button;
            if (tiklananButon == null) return;

            int gun;

            if (!int.TryParse(tiklananButon.Name.Replace("gun", ""), out gun))
                return;

            if (radioCokluSecimModu.Checked)
            {
                TemizleVePasifYap(this);
                if (seciliGunler.Contains(gun))
                {
                    seciliGunler.Remove(gun);
                    ButonRenginiVeriyeGoreAyarla(tiklananButon, new DateTime(mevcutYil, mevcutAy, gun));
                }
                else
                {
                    seciliGunler.Add(gun);
                    tiklananButon.BackColor = Color.FromArgb(146, 164, 252);
                }

                foreach (TextBox txt in TumTextBoxlariBul(this))
                {
                    if (calismaTipiToTextBox.ContainsValue(txt.Name))
                    {
                        txt.ReadOnly = false;
                        txt.Enabled = true;
                    }
                }

                selectedButton = null;
                seciliGun = 0;
                labelGun.Text = "TOPLU SEÇİM";
            }
            else
            {
                if (selectedButton != null && selectedButton != tiklananButon)
                {
                    int eskiGun;

                    if (int.TryParse(selectedButton.Name.Replace("gun", ""), out eskiGun))
                    {
                        Button eskiButon = Controls.Find("gun" + eskiGun, true).FirstOrDefault() as Button;

                        if (eskiButon != null)
                        {
                            ButonRenginiVeriyeGoreAyarla(eskiButon, new DateTime(mevcutYil, mevcutAy, eskiGun));
                        }
                    }
                }

                seciliGun = gun;
                selectedButton = tiklananButon;
                tiklananButon.BackColor = Color.FromArgb(146, 164, 252);
                labelGun.Text = $"{new DateTime(mevcutYil, mevcutAy, seciliGun).ToString("dddd", new CultureInfo("tr-TR")).ToUpper()}/{new DateTime(mevcutYil, mevcutAy, seciliGun).ToString("MMMM", new CultureInfo("tr-TR")).ToUpper()} {mevcutYil}";
                TemizleVePasifYap(this);
                bool veriVar = false;
                using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
                {
                    conn.Open();
                    string query = "SELECT CalismaTipi, Saat FROM VeriGirisleri WHERE SicilNo = @SicilNo AND CONVERT(date, Tarih) = @Tarih";

                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
                        cmd.Parameters.AddWithValue("@Tarih", new DateTime(mevcutYil, mevcutAy, seciliGun));
                        SqlDataReader reader = cmd.ExecuteReader();

                        while (reader.Read())
                        {
                            veriVar = true;
                            string calismaTipi = reader["CalismaTipi"].ToString().Trim();
                            string saat = reader["Saat"].ToString();

                            if (calismaTipiToTextBox.TryGetValue(calismaTipi, out string textBoxName))
                            {
                                TextBox txt = this.Controls.Find(textBoxName, true).FirstOrDefault() as TextBox;

                                if (txt != null)
                                {
                                    txt.Text = saat;
                                    txt.Enabled = true;
                                    txt.ReadOnly = false;
                                }
                            }
                        }
                    }
                }

                if (!veriVar)
                {
                    selectedTextBox = null;

                    foreach (TextBox txt in TumTextBoxlariBul(this))
                    {
                        if (calismaTipiToTextBox.ContainsValue(txt.Name))
                        {
                            txt.ReadOnly = false;
                            txt.Enabled = true;
                        }
                    }
                }
            }
        }
        #endregion

        #region İzin Tipleri TextBox'larında Olan Olaylar
        private void TextBox_Focused(object sender, EventArgs e)
        {
            TextBox txt = sender as TextBox;
            if (txt == null) return;

            if (selectedTextBox != null && selectedTextBox != txt)
            {
                txt.Enabled = false;
                return;
            }

            if (selectedTextBox == null)
                selectedTextBox = txt;

            if (sabitDegerTextBoxlari.ContainsKey(txt.Name) && string.IsNullOrWhiteSpace(txt.Text))
            {
                txt.Text = sabitDegerTextBoxlari[txt.Name];
                txt.ReadOnly = true;
            }
            else
            {
                txt.ReadOnly = false;
            }

            foreach (TextBox other in TumTextBoxlariBul(this))
            {
                if (other != txt)
                    other.Enabled = false;
            }
        }
        #endregion

        #region İzin Tipleri TextBox'larındaki İşlemler Bittiğinde Olanlar     
        private void TextBox_Leave(object sender, EventArgs e)
        {
            TextBox txt = sender as TextBox;
            if (txt == null) return;

            if (sabitDegerTextBoxlari.ContainsKey(txt.Name))
            {
                string sabitDeger = sabitDegerTextBoxlari[txt.Name];

                if (!string.IsNullOrWhiteSpace(txt.Text) && txt.Text.Trim() != sabitDeger)
                {
                    MessageBox.Show($"Bu kutuya yalnızca {sabitDeger} değeri girilebilir!", "Uyarı",
                                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txt.Text = sabitDeger;
                }
            }

            foreach (TextBox other in TumTextBoxlariBul(this))
            {
                other.Enabled = true;
                other.ReadOnly = false;
            }

            selectedTextBox = null;
        }
        #endregion

        #region Excele Dönüştürme Metotu
        public void ExceleDonustur(DataTable dt, string filePath)
        {
            try
            {
                ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
                using (var package = new OfficeOpenXml.ExcelPackage())
                {
                    var worksheet = package.Workbook.Worksheets.Add("Rapor");
                    worksheet.Cells["A1"].Value = dt.Rows.Count + 1;
                    worksheet.Cells["B1"].LoadFromDataTable(dt, true);
                    int totalRows = dt.Rows.Count + 1;
                    int totalCols = dt.Columns.Count;
                    for (int col = 7; col <= totalCols; col++)
                    {
                        var headerCell = worksheet.Cells[1, col + 1];
                        string headerText = headerCell.Text;
                        bool gunMu = headerText.Contains("(Gün)");
                        for (int row = 3; row <= totalRows; row++)
                        {
                            var cell = worksheet.Cells[row, col + 1];
                            string cellText = cell.Text?.Replace(",", ".");
                            if (double.TryParse(cellText, NumberStyles.Any, CultureInfo.InvariantCulture, out double numericValue))
                            {
                                if (gunMu)
                                {
                                    cell.Value = (int)numericValue;
                                    cell.Style.Numberformat.Format = "0";
                                }
                                else
                                {
                                    cell.Value = numericValue;
                                    cell.Style.Numberformat.Format = "#,##0.00";
                                }
                            }
                        }
                    }
                    package.SaveAs(new FileInfo(filePath));
                }
                MessageBox.Show("Excel'e başarıyla aktarıldı!", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        #endregion

        #region Puantaj Oluşturma Butonuna Tıklandığında Olanlar
        private void puantajOlusturButonu_Click(object sender, EventArgs e)
        {
            DateTime secilenTarih = Convert.ToDateTime(aySecimiBox.SelectedItem.ToString());
            DataTable puantajSablon = new DataTable();
            puantajSablon.Columns.Add("Sicil Numarası");
            puantajSablon.Columns.Add("Ad");
            puantajSablon.Columns.Add("Soyad");
            puantajSablon.Columns.Add("Firma");
            puantajSablon.Columns.Add("Bölüm");
            puantajSablon.Columns.Add("İşyeri");
            puantajSablon.Columns.Add("Normal(Saat)");
            puantajSablon.Columns.Add("Hafta Tatili(Gün)");
            puantajSablon.Columns.Add("Resmi Tatil(Gün)");
            puantajSablon.Columns.Add("Ücretli İzin(Gün)");
            puantajSablon.Columns.Add("Ücretsiz İzin(Saat)");
            puantajSablon.Columns.Add("RAPOR(Gün)");
            puantajSablon.Columns.Add("Fazla Mesai (1)(Saat)");
            puantajSablon.Columns.Add("Fazla Çalışma(Saat)");
            puantajSablon.Columns.Add("Fazla Mesai %125(Saat)");
            puantajSablon.Columns.Add("RESMİ TATİL(Saat)");
            puantajSablon.Columns.Add("SSK Eksik Çalışma Nedeni");
            puantajSablon.Columns.Add("İşkur Eksik Çalışma Nedeni");
            puantajSablon.Rows.Add("900001", "900002", "900003", "910001", "910002", "910003", "010013", "010022", "010032", "010042", "010063", "010072", "020013", "020023", "020083", "020073", "900008", "900009");


            if (aktifKullanici == "ADMIN" || aktifKullanici == "MERVAN DEMİR" || aktifKullanici == "BERİL ÖZTÜRK")
            {
                DateTime seciliTarih = DateTime.ParseExact("01 " + aySecimiBox.SelectedItem.ToString(), "dd MMMM yyyy", new CultureInfo("tr-TR"));
                string aySonuStr = new DateTime(seciliTarih.Year, seciliTarih.Month, DateTime.DaysInMonth(seciliTarih.Year, seciliTarih.Month)).ToString("yyyy-MM-dd");
                sicillerTablosu = db.ExecuteDataTable($@"SELECT * FROM Siciller WHERE IseGirisTarihi <= '{aySonuStr}' AND (IstenCikisTarihi IS NULL OR IstenCikisTarihi >= '{seciliTarih:yyyy-MM-dd}')");
                calismaSaatleriTablosu = db.ExecuteDataTable($"SELECT SicilNo, Ad, Soyad,Tarih, CalismaTipi, Saat " +
                $"FROM VeriGirisleri " +
                $"WHERE MONTH(Tarih) = {secilenTarih.Month} " +
                $"AND YEAR(Tarih) = {secilenTarih.Year}");
            }
            else
            {
                int firmaId = Convert.ToInt32(firmaBox.SelectedValue);
                int isyeriId = Convert.ToInt32(isyeriBox.SelectedValue);
                DateTime seciliTarih = DateTime.ParseExact("01 " + aySecimiBox.SelectedItem.ToString(), "dd MMMM yyyy", new CultureInfo("tr-TR"));
                string aySonuStr = new DateTime(seciliTarih.Year, seciliTarih.Month, DateTime.DaysInMonth(seciliTarih.Year, seciliTarih.Month)).ToString("yyyy-MM-dd");
                sicillerTablosu = db.ExecuteDataTable($@"SELECT * FROM Siciller WHERE Firma = {firmaId} AND Isyeri = {isyeriId} AND IseGirisTarihi <= '{aySonuStr}' AND (IstenCikisTarihi IS NULL OR IstenCikisTarihi >= '{seciliTarih:yyyy-MM-dd}')");
                calismaSaatleriTablosu = db.ExecuteDataTable($"SELECT VG.SicilNo, " +
                    $"VG.Ad, " +
                    $"VG.Soyad," +
                    $"VG.Tarih, " +
                    $"VG.CalismaTipi, " +
                    $"VG.Saat FROM VeriGirisleri AS VG " +
                    $"INNER JOIN Siciller AS S ON VG.SicilNo=S.SicilNo " +
                    $"WHERE MONTH(VG.Tarih) = {secilenTarih.Month} AND YEAR(VG.Tarih) = {secilenTarih.Year} " +
                    $"AND S.Firma={firmaId} AND S.Isyeri={isyeriId}");
            }
            sicillerTablosu.Columns.Remove("TCKimlikNo");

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
                DataRow newRow = puantajSablon.NewRow();
                newRow["Sicil Numarası"] = row["SicilNo"];
                newRow["Ad"] = row["Ad"];
                newRow["Soyad"] = row["Soyad"];
                newRow["Firma"] = row["Firma"];
                newRow["Bölüm"] = row["Bolum"];
                newRow["İşyeri"] = row["Isyeri"];

                var kisiSaatleri = toplamSaatler.Where(x => x.SicilNo == row["SicilNo"].ToString());
                var saatGruplari = kisiSaatleri.ToDictionary(x => x.CalismaTipi, x => x.ToplamSaat);
                var gunGruplari = kisiSaatleri.ToDictionary(x => x.CalismaTipi, x => x.GunSayisi);

                #region SAAT BAZINDA KİŞİNİN VERİLERİ
                decimal ngSaat = saatGruplari.ContainsKey("NG") ? saatGruplari["NG"] : 0;
                decimal fm1Saat = saatGruplari.ContainsKey("FM1") ? saatGruplari["FM1"] : 0;
                decimal uiSaat = saatGruplari.ContainsKey("Üİ") ? saatGruplari["Üİ"] : 0;
                decimal rSaat = saatGruplari.ContainsKey("R") ? saatGruplari["R"] : 0;
                decimal htSaat = saatGruplari.ContainsKey("HT") ? saatGruplari["HT"] : 0;
                decimal htmSaat = saatGruplari.ContainsKey("HTM") ? saatGruplari["HTM"] : 0;
                decimal yiSaat = saatGruplari.ContainsKey("Yİ") ? saatGruplari["Yİ"] : 0;
                decimal rtSaat = saatGruplari.ContainsKey("RT") ? saatGruplari["RT"] : 0;
                decimal eiSaat = saatGruplari.ContainsKey("Eİ") ? saatGruplari["Eİ"] : 0;
                decimal oiSaat = saatGruplari.ContainsKey("Öİ") ? saatGruplari["Öİ"] : 0;
                decimal diSaat = saatGruplari.ContainsKey("Dİ") ? saatGruplari["Dİ"] : 0;
                decimal dSaat = saatGruplari.ContainsKey("D") ? saatGruplari["D"] : 0;
                decimal bSaat = saatGruplari.ContainsKey("B") ? saatGruplari["B"] : 0;
                decimal bbSaat = saatGruplari.ContainsKey("BB") ? saatGruplari["BB"] : 0;
                decimal bbfSaat = saatGruplari.ContainsKey("BBF") ? saatGruplari["BBF"] : 0;
                decimal aSaat = saatGruplari.ContainsKey("A") ? saatGruplari["A"] : 0;
                decimal aaSaat = saatGruplari.ContainsKey("AA") ? saatGruplari["AA"] : 0;
                decimal aafSaat = saatGruplari.ContainsKey("AAF") ? saatGruplari["AAF"] : 0;
                decimal rrSaat = saatGruplari.ContainsKey("RR") ? saatGruplari["RR"] : 0;
                #endregion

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

                #region Hafta Tatili(Gün) SÜTUNU
                int haftaTatiliGun = 0;
                haftaTatiliGun = htmGun + htGun;
                newRow["Hafta Tatili(Gün)"] = haftaTatiliGun;
                #endregion

                #region Resmi Tatil(Gün) SÜTUNU
                int resmiTatilGun = 0;
                resmiTatilGun = rtGun + bGun + bbGun + bbfGun + aafGun;
                newRow["Resmi Tatil(Gün)"] = resmiTatilGun;
                #endregion

                #region Ücretli İzin(Gün) SÜTUNU
                int ucretliIzinGun = 0;
                ucretliIzinGun = yiGun;
                newRow["Ücretli İzin(Gün)"] = ucretliIzinGun;
                #endregion

                #region Ücretsiz İzin(Saat) SÜTUNU
                decimal ucretsizIzinSaat = 0;
                ucretsizIzinSaat = uiSaat + dSaat;
                newRow["Ücretsiz İzin(Saat)"] = ucretsizIzinSaat;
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

                var sonuc = RaporGunVeNGyeYazilacakGunHesapla(raporTarihleri);
                int raporluGun = sonuc.raporGunSayisi;
                int raporKaynakliNgGun = sonuc.ngGunSayisi;
                decimal raporKaynakliNgSaat = raporKaynakliNgGun * 7.5m;
                newRow["RAPOR(Gün)"] = raporluGun + rrGun;

                decimal normalSaat = aSaat + diSaat + oiSaat + eiSaat + ngSaat + ((aaGun + fm1Gun) * 7.5m) + raporKaynakliNgSaat;
                bool rGunVarMi = (raporluGun > 2);
                int rGunVarlikNG = rGunVarMi ? 1 : 0;

                if (uiGun + dGun + rGunVarlikNG + rrGun != 0)
                {
                    if (raporluGun <= 2)
                    {
                        newRow["Normal(Saat)"] = normalSaat;
                    }
                    else
                    {
                        newRow["Normal(Saat)"] = normalSaat;
                    }
                }
                else
                {
                    newRow["Normal(Saat)"] = normalSaat;
                }
                #endregion

                #region Fazla Mesai (1)(Saat) SÜTUNU
                decimal fazlaMesaiSaat = 0;
                fazlaMesaiSaat = fm1Saat - (fm1Gun * 7.5m);
                newRow["Fazla Mesai (1)(Saat)"] = fazlaMesaiSaat;
                #endregion

                #region Fazla Çalışma(Saat) SÜTUNU
                decimal fazlaCalismaSaat = 0;
                decimal aafHesap = 0;
                decimal bbfHesap = 0;
                if (aafSaat >= 3.75m)
                {
                    aafHesap = aafSaat - (aafGun * 3.75m);
                }
                if (bbfSaat >= 7.5m)
                {
                    bbfHesap = bbfSaat - (bbfGun * 7.5m);
                }
                fazlaCalismaSaat = aafHesap + bbfHesap + htmSaat;
                newRow["Fazla Çalışma(Saat)"] = fazlaCalismaSaat;
                #endregion

                #region Fazla Mesai %125(Saat) SÜTUNU
                if (sicillerTablosu.Columns.Contains("DokPersoneliMi") && Convert.ToInt32(row["DokPersoneliMi"]) == 1)
                {
                    newRow["Fazla Mesai %125(Saat)"] = (ngGun + fm1Gun) * 3;
                }
                else
                {
                    newRow["Fazla Mesai %125(Saat)"] = " ";
                }
                #endregion

                #region RESMİ TATİL(Saat) SÜTUNU
                decimal resmiTatilSaat = 0;
                resmiTatilSaat = aaSaat + (aafGun * 3.75m) + bbSaat + (bbfGun * 7.5m);
                newRow["RESMİ TATİL(Saat)"] = resmiTatilSaat;
                #endregion


                #region SSK Eksik Çalışma Nedeni SÜTUNU
                string sskEksikNedeni;
                int uiGunVarlik;
                int rGunVarlik;
                int dGunVarlik;
                int rrGunVarlik;
                bool uiGunSorgu = gunGruplari.ContainsKey("Üİ");
                bool dGunSorgu = gunGruplari.ContainsKey("D");
                bool rrGunSorgu = gunGruplari.ContainsKey("RR");
                if (uiGunSorgu == true)
                {
                    uiGunVarlik = 1;
                }
                else
                {
                    uiGunVarlik = 0;
                }

                if (rrGunSorgu == true)
                {
                    rrGunVarlik = 1;
                }
                else
                {
                    rrGunVarlik = 0;
                }

                if (raporluGun >= 1)
                {
                    rGunVarlik = 1;
                }
                else
                {
                    rGunVarlik = 0;
                }

                if (dGunSorgu == true)
                {
                    dGunVarlik = 1;
                }
                else
                {
                    dGunVarlik = 0;
                }

                if (uiGunVarlik == 1 && rGunVarlik + dGunVarlik + rrGunVarlik == 0)
                {
                    sskEksikNedeni = "21";
                    newRow["SSK Eksik Çalışma Nedeni"] = sskEksikNedeni;
                }
                else if (rGunVarlik == 1 && uiGunVarlik + dGunVarlik + rrGunVarlik == 0)
                {
                    sskEksikNedeni = "1";
                    newRow["SSK Eksik Çalışma Nedeni"] = sskEksikNedeni;
                }
                else if (rrGunVarlik == 1 && uiGunVarlik + dGunVarlik + rGunVarlik == 0)
                {
                    sskEksikNedeni = "1";
                    newRow["SSK Eksik Çalışma Nedeni"] = sskEksikNedeni;
                }
                else if (dGunVarlik == 1 && uiGunVarlik + rGunVarlik + rrGunVarlik == 0)
                {
                    sskEksikNedeni = "15";
                    newRow["SSK Eksik Çalışma Nedeni"] = sskEksikNedeni;
                }
                else if (uiGunVarlik + rGunVarlik + dGunVarlik + rrGunVarlik > 1)
                {
                    sskEksikNedeni = "12";
                    newRow["SSK Eksik Çalışma Nedeni"] = sskEksikNedeni;
                }
                else
                {
                    sskEksikNedeni = "0";
                    newRow["SSK Eksik Çalışma Nedeni"] = sskEksikNedeni;
                }
                #endregion

                #region İşkur Eksik Çalışma Nedeni SÜTUNU
                string iskurEksikNedeni;
                if (raporluGun >= 1)
                {
                    iskurEksikNedeni = "1";
                    newRow["İşkur Eksik Çalışma Nedeni"] = iskurEksikNedeni;
                }
                else if (rrGun > 0)
                {
                    iskurEksikNedeni = "1";
                    newRow["İşkur Eksik Çalışma Nedeni"] = iskurEksikNedeni;
                }
                else if (uiGun > 0 && rGun <= 2)
                {
                    iskurEksikNedeni = "2";
                    newRow["İşkur Eksik Çalışma Nedeni"] = iskurEksikNedeni;
                }
                else if (rGun > 2 && uiGun > 0)
                {
                    iskurEksikNedeni = "1";
                    newRow["İşkur Eksik Çalışma Nedeni"] = iskurEksikNedeni;
                }
                else
                {
                    iskurEksikNedeni = "0";
                    newRow["İşkur Eksik Çalışma Nedeni"] = iskurEksikNedeni;
                }
                #endregion

                puantajSablon.Rows.Add(newRow);
            }

            DenklestirmeYap(puantajSablon);

            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Filter = "Excel Dosyası | *.xlsx";
            saveFileDialog.Title = "Excel Dosyasını Kaydet";
            saveFileDialog.FileName = $"{secilenTarih.Year.ToString()} {secilenTarih.ToString("MMMM")} Ayı Puantaj Exceli.xlsx";
            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                ExceleDonustur(puantajSablon, saveFileDialog.FileName);
            }
            Logger.LogKaydiEkle(aktifKullanici, $"PUANTAJ EXCEL'E AKTARILDI - Ay: {secilenTarih.ToString("MMMM yyyy", new CultureInfo("tr-TR"))}");
        }
        #endregion

        #region Veri İşleme Ekranı Kapatıldığında Olanlar
        private void veriIslemeFormu_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (!cikisLoguAtildi && !string.IsNullOrWhiteSpace(aktifKullanici))
            {
                Logger.LogKaydiEkle(aktifKullanici, "SİSTEMDEN ÇIKIŞ YAPTI");
                cikisLoguAtildi = true;
            }
            Application.Exit();
        }
        #endregion

        #region DataGridView İçin Stil Oluşturma Metodu
        public static void StilVerDataGridView(DataGridView dgv)
        {
            #region Alternatif Satır Renkleri (Zebra Stili)
            dgv.AlternatingRowsDefaultCellStyle.BackColor = Color.LightGray;
            dgv.DefaultCellStyle.BackColor = Color.White;
            dgv.DefaultCellStyle.SelectionBackColor = Color.DarkBlue;
            dgv.DefaultCellStyle.SelectionForeColor = Color.White;
            #endregion

            #region Sütun Başlıkları Stili
            dgv.ColumnHeadersDefaultCellStyle.BackColor = Color.Navy;
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Arial", 10, FontStyle.Bold);
            dgv.EnableHeadersVisualStyles = false;
            #endregion

            #region Hücre ve Kenarlık Ayarları
            dgv.DefaultCellStyle.Font = new Font("Segoe UI Light", 10);
            dgv.BorderStyle = BorderStyle.None;
            dgv.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            dgv.RowHeadersVisible = false;
            #endregion

            #region Satır Yüksekliği
            dgv.RowTemplate.Height = 30;
            #endregion

            #region Otomatik Genişleyen Sütunlar
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
            #endregion
        }
        #endregion

        #region İşlem Ekranı Tablosundaki Verilerin Yüklenmesi
        private void VerileriYukle()
        {
            int firmaId = Convert.ToInt32(firmaBox.SelectedValue);
            int isyeriId = Convert.ToInt32(isyeriBox.SelectedValue);
            if (string.IsNullOrWhiteSpace(sicilNoLabel.Text))
                return;

            db = new DBManager();
            db.OpenConnection();

            string query = @"
        DECLARE @Baslangic DATE = @StartDate;
        DECLARE @Bitis DATE = @EndDate;

        DECLARE @cols NVARCHAR(MAX) = '';
        DECLARE @colsWithISNULL NVARCHAR(MAX) = '';

        SELECT 
            @cols = STRING_AGG(QUOTENAME(CONVERT(varchar, Tarih, 104)), ','),
            @colsWithISNULL = STRING_AGG('ISNULL(P.' + QUOTENAME(CONVERT(varchar, Tarih, 104)) + ', '''') AS ' + QUOTENAME(CONVERT(varchar, Tarih, 104)), ', ')
        FROM (
            SELECT DATEADD(DAY, number, @Baslangic) AS Tarih
            FROM master..spt_values
            WHERE type = 'P'
              AND number <= DATEDIFF(DAY, @Baslangic, @Bitis)
        ) AS Gunler;

        DECLARE @sql NVARCHAR(MAX) = '
        SELECT 
            S.SicilNo AS [Sicil No],
            S.Ad + '' '' + S.Soyad AS [Adı Soyadı],
            ' + @colsWithISNULL + ',
            MAX(VG.Tarih) AS SonVeriTarihi
        FROM Siciller S
        LEFT JOIN (
            SELECT V.SicilNo, CONVERT(varchar, V.Tarih, 104) AS Tarih, V.CalismaTipi + '' - '' + CAST(V.Saat AS varchar) AS CalismaTipi
            FROM VeriGirisleri V
            WHERE V.Tarih BETWEEN @Baslangic AND @Bitis
        ) AS SourceTable
        PIVOT (
            MAX(CalismaTipi) FOR Tarih IN (' + @cols + ')
        ) AS P ON S.SicilNo = P.SicilNo
        LEFT JOIN VeriGirisleri VG ON S.SicilNo = VG.SicilNo AND VG.Tarih BETWEEN @Baslangic AND @Bitis
        WHERE S.Firma = @Firma AND S.Isyeri = @Isyeri
          AND S.IseGirisTarihi <= @Bitis
          AND (S.IstenCikisTarihi IS NULL OR S.IstenCikisTarihi >= @Baslangic)
        GROUP BY S.SicilNo, S.Ad, S.Soyad, ' + @cols + '
        ORDER BY 
            CASE WHEN MAX(VG.Tarih) IS NULL THEN 1 ELSE 0 END,
            MAX(VG.Tarih) DESC';

        EXEC sp_executesql 
            @sql, 
            N'@Firma INT, @Isyeri INT, @Baslangic DATE, @Bitis DATE', 
            @Firma = @FirmaId, 
            @Isyeri = @IsyeriId, 
            @Baslangic = @StartDate, 
            @Bitis = @EndDate;
        ";

            SqlCommand cmd = new SqlCommand(query, db.GetConnection());
            DateTime baslangic = new DateTime(mevcutYil, mevcutAy, 1);
            DateTime bitis = new DateTime(mevcutYil, mevcutAy, DateTime.DaysInMonth(mevcutYil, mevcutAy));
            cmd.Parameters.AddWithValue("@FirmaId", firmaId);
            cmd.Parameters.AddWithValue("@IsyeriId", isyeriId);
            cmd.Parameters.AddWithValue("@StartDate", baslangic);
            cmd.Parameters.AddWithValue("@EndDate", bitis);
            DataTable dt = new DataTable();
            try
            {
                SqlDataAdapter da = new SqlDataAdapter(cmd);
                da.Fill(dt);
            }
            finally
            {
                db.CloseConnection();
            }
            if (dt.Columns.Contains("SonVeriTarihi"))
                dt.Columns.Remove("SonVeriTarihi");
            dgVeriler.DataSource = dt;
            foreach (DataGridViewColumn column in dgVeriler.Columns)
            {
                if (DateTime.TryParseExact(column.HeaderText, "dd.MM.yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime tarih))
                {
                    string gunAdi = tarih.ToString("dddd", new CultureInfo("tr-TR"));
                    column.HeaderText = $"{tarih:dd.MM.yyyy} {gunAdi}";
                }
            }
        }
        #endregion

        #region Temizleme Butonuna Tıklandığında Olanlar
        private void temizleButonu_Click(object sender, EventArgs e)
        {
            #region ÇOKLU MOD 
            db = new DBManager();
            if (radioCokluSecimModu.Checked)
            {
                if (seciliGunler.Count == 0)
                {
                    MessageBox.Show("Lütfen gün seçin.", "Uyarı");
                    return;
                }
                db.OpenConnection();
                foreach (int gun in seciliGunler)
                {
                    DateTime tarih = new DateTime(mevcutYil, mevcutAy, gun);
                    SqlCommand eskiVeriCek = new SqlCommand("SELECT CalismaTipi, Saat FROM VeriGirisleri WHERE SicilNo = @SicilNo AND Tarih = @Tarih", db.GetConnection());
                    eskiVeriCek.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
                    eskiVeriCek.Parameters.AddWithValue("@Tarih", tarih);
                    string eskiData = "";
                    using (SqlDataReader reader = eskiVeriCek.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            eskiData += $"[{reader["CalismaTipi"]} - {reader["Saat"]}], ";
                        }
                    }
                    if (!string.IsNullOrEmpty(eskiData))
                    {
                        eskiData = eskiData.TrimEnd(',', ' ');
                        Logger.LogKaydiEkle(aktifKullanici, $"TOPLU TEMİZLEME - SicilNo: {sicilNoLabel.Text}, Gün: {tarih:dd.MM.yyyy}, Eski Veri: {eskiData}");
                    }
                    db.CloseConnection();
                    db.OpenConnection();
                    SqlCommand sil = new SqlCommand("DELETE FROM VeriGirisleri WHERE SicilNo = @SicilNo AND Tarih = @Tarih", db.GetConnection());
                    sil.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
                    sil.Parameters.AddWithValue("@Tarih", tarih);
                    sil.ExecuteNonQuery();
                }
                db.CloseConnection();
                VerileriYukle();
                ButonRenkleriGuncelle();
                foreach (TextBox txt in TumTextBoxlariBul(this))
                {
                    if (calismaTipiToTextBox.ContainsValue(txt.Name))
                    {
                        txt.Clear();
                        txt.Enabled = true;
                        txt.ReadOnly = false;
                    }
                }
                MessageBox.Show("Seçili gün(ler) temizlendi. Yeni veriyi girip Kaydet'e basabilirsiniz.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                VeriDurumuGoster();
                return;
            }
            #endregion

            #region TEKLİ MOD
            if (seciliGun == 0 || selectedButton == null)
            {
                MessageBox.Show("Lütfen önce bir gün seçin.", "Uyarı");
                return;
            }
            DateTime tekilTarih = new DateTime(mevcutYil, mevcutAy, seciliGun);
            db.OpenConnection();
            SqlCommand veriCek = new SqlCommand("SELECT CalismaTipi, Saat FROM VeriGirisleri WHERE SicilNo = @SicilNo AND Tarih = @Tarih", db.GetConnection());
            veriCek.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
            veriCek.Parameters.AddWithValue("@Tarih", tekilTarih);
            string eskiVeri = "";
            using (SqlDataReader reader = veriCek.ExecuteReader())
            {
                while (reader.Read())
                {
                    eskiVeri += $"[{reader["CalismaTipi"]} - {reader["Saat"]}], ";
                }
            }
            if (!string.IsNullOrEmpty(eskiVeri))
            {
                eskiVeri = eskiVeri.TrimEnd(',', ' ');
                Logger.LogKaydiEkle(aktifKullanici, $"TEKİL TEMİZLEME - SicilNo: {sicilNoLabel.Text}, Gün: {tekilTarih:dd.MM.yyyy}, Eski Veri: {eskiVeri}");
            }
            db.CloseConnection();

            db.OpenConnection();
            SqlCommand silTek = new SqlCommand("DELETE FROM VeriGirisleri WHERE SicilNo = @SicilNo AND Tarih = @Tarih", db.GetConnection());
            silTek.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
            silTek.Parameters.AddWithValue("@Tarih", tekilTarih);
            silTek.ExecuteNonQuery();
            db.CloseConnection();
            VerileriYukle();
            ButonRenkleriGuncelle();
            foreach (TextBox txt in TumTextBoxlariBul(this))
            {
                if (calismaTipiToTextBox.ContainsValue(txt.Name))
                {
                    txt.Clear();
                    txt.Enabled = true;
                    txt.ReadOnly = false;
                }
            }
            MessageBox.Show("Seçilen gün temizlendi. Yeni veriyi girip Kaydet'e basabilirsiniz.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            VeriDurumuGoster();
            #endregion
        }
        #endregion

        #region Veriye Göre Buton Rengi Ayarlayan Metot
        private void ButonRenginiVeriyeGoreAyarla(Button btn, DateTime tarih)
        {
            using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
            {
                conn.Open();
                string query = "SELECT CalismaTipi FROM VeriGirisleri WHERE SicilNo = @SicilNo AND CONVERT(date, Tarih) = @Tarih";

                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
                    cmd.Parameters.AddWithValue("@Tarih", tarih);
                    SqlDataReader reader = cmd.ExecuteReader();
                    HashSet<string> calismaTipleri = new HashSet<string>();

                    while (reader.Read())
                    {
                        calismaTipleri.Add(reader["CalismaTipi"].ToString().Trim());
                    }

                    if (calismaTipleri.Count == 0)
                    {
                        btn.BackColor = Color.White;
                    }
                    else if (calismaTipleri.Contains("NG"))
                    {
                        btn.BackColor = Color.FromArgb(252, 213, 180);
                    }
                    else if (calismaTipleri.Contains("HT"))
                    {
                        btn.BackColor = Color.FromArgb(97, 104, 154);
                    }
                    else if (calismaTipleri.Overlaps(new[] { "R", "Üİ", "D", "RR" }))
                    {
                        btn.BackColor = Color.Red;
                    }
                    else if (calismaTipleri.Overlaps(new[] { "Yİ", "Eİ", "Öİ", "Dİ" }))
                    {
                        btn.BackColor = Color.Yellow;
                    }
                    else if (calismaTipleri.Overlaps(new[] { "BB", "BBF", "AA", "AAF", "HTM" }))
                    {
                        btn.BackColor = Color.Green;
                    }
                    else if (calismaTipleri.Overlaps(new[] { "B", "A", "RT" }))
                    {
                        btn.BackColor = Color.FromArgb(170, 160, 218);
                    }
                    else if (calismaTipleri.Contains("FM1"))
                    {
                        btn.BackColor = Color.Orange;
                    }
                    else
                    {
                        btn.BackColor = Color.White;
                    }
                }
            }
        }

        #endregion

        #region Renk Açıklamalarını Gösteren Buton
        private void btnLejantGoster_Click(object sender, EventArgs e)
        {
            panelLejant.Visible = !panelLejant.Visible;
            if (panelLejant.Visible)
            {
                btnLejantGoster.Text = "Renk Açıklamalarını Gizle ▲";
                panelLejant.BringToFront();
            }
            else
            {
                btnLejantGoster.Text = "Renk Açıklamalarını Göster ▼";
            }
        }
        #endregion

        #region Çalışma Tipi Kısa Kodlarını Gösteren Buton
        private void btnKodlariGoster_Click(object sender, EventArgs e)
        {
            panelKisaKod.Visible = !panelKisaKod.Visible;
            if (panelKisaKod.Visible)
            {
                panelKisaKod.BringToFront();
                btnKodlariGoster.Text = "Kısa Kodları Gizle ▲";
            }
            else
            {
                btnKodlariGoster.Text = "Kısa Kodları Göster ▼";
            }
        }
        #endregion

        #region Sicile Göre Şirketteki Veri Durumu Labelini Güncelleyen Metot
        private void VeriDurumuGoster()
        {
            if (firmaBox.SelectedValue == null || isyeriBox.SelectedValue == null || aySecimiBox.SelectedItem == null)
                return;

            string[] secilenAyYil = aySecimiBox.SelectedItem.ToString().Split(' ');
            int ay = DateTime.ParseExact(secilenAyYil[0], "MMMM", new CultureInfo("tr-TR")).Month;
            int yil = int.Parse(secilenAyYil[1]);

            DateTime ayBaslangic = new DateTime(yil, ay, 1);
            DateTime ayBitis = new DateTime(yil, ay, DateTime.DaysInMonth(yil, ay));

            int firmaId = Convert.ToInt32(firmaBox.SelectedValue);
            int isyeriId = Convert.ToInt32(isyeriBox.SelectedValue);

            db = new DBManager();
            db.OpenConnection();
            SqlCommand kisilerCmd = new SqlCommand(
 @"SELECT SicilNo, Ad, Soyad, IseGirisTarihi, IstenCikisTarihi
          FROM Siciller 
          WHERE Firma = @Firma 
            AND Isyeri = @Isyeri
            AND IseGirisTarihi <= @AyBitis
            AND (IstenCikisTarihi IS NULL OR IstenCikisTarihi >= @AyBaslangic)", db.GetConnection());

            kisilerCmd.Parameters.AddWithValue("@Firma", firmaId);
            kisilerCmd.Parameters.AddWithValue("@Isyeri", isyeriId);
            kisilerCmd.Parameters.AddWithValue("@AyBaslangic", ayBaslangic);
            kisilerCmd.Parameters.AddWithValue("@AyBitis", ayBitis);

            List<string> sicilListesi = new List<string>();
            int toplamBeklenenVeri = 0;
            Dictionary<string, int> kisiBeklenenGun = new Dictionary<string, int>();

            SqlDataReader reader = kisilerCmd.ExecuteReader();
            Dictionary<string, DateTime> iseGirisTarihleri = new Dictionary<string, DateTime>();

            while (reader.Read())
            {
                string sicilNo = reader["SicilNo"].ToString();
                DateTime iseGiris = Convert.ToDateTime(reader["IseGirisTarihi"]);
                DateTime baslangic = (iseGiris > ayBaslangic) ? iseGiris : ayBaslangic;

                DateTime bitis;
                if (reader["IstenCikisTarihi"] != DBNull.Value)
                {
                    DateTime istenCikis = Convert.ToDateTime(reader["IstenCikisTarihi"]);
                    bitis = (istenCikis < ayBitis) ? istenCikis : ayBitis;
                }
                else
                {
                    bitis = ayBitis;
                }

                if (bitis < baslangic)
                    continue;

                int gunSayisi = (bitis - baslangic).Days + 1;
                toplamBeklenenVeri += gunSayisi;
                sicilListesi.Add(sicilNo);
                kisiBeklenenGun[sicilNo] = gunSayisi;
                iseGirisTarihleri[sicilNo] = iseGiris;
            }
            reader.Close();

            if (sicilListesi.Count == 0)
            {
                richVeriDurumu.Text = "Bu ayda işe başlamış personel bulunamadı.";
                db.CloseConnection();
                return;
            }

            string girisQuery = @"SELECT SicilNo, COUNT(*) AS VeriSayisi 
                                 FROM VeriGirisleri 
                                 WHERE MONTH(Tarih) = @Ay AND YEAR(Tarih) = @Yil 
                                 AND SicilNo IN (" + string.Join(",", sicilListesi.Select(s => $"'{s}'")) + @")
                                 GROUP BY SicilNo";

            SqlCommand girisCmd = new SqlCommand(girisQuery, db.GetConnection());
            girisCmd.Parameters.AddWithValue("@Ay", ay);
            girisCmd.Parameters.AddWithValue("@Yil", yil);

            SqlDataReader girisReader = girisCmd.ExecuteReader();
            int toplamVeri = 0;
            Dictionary<string, int> girilenVeriler = new Dictionary<string, int>();

            while (girisReader.Read())
            {
                string sicilNo = girisReader["SicilNo"].ToString();
                int girilen = Convert.ToInt32(girisReader["VeriSayisi"]);
                toplamVeri += girilen;
                girilenVeriler[sicilNo] = girilen;
            }
            girisReader.Close();

            int eksik = toplamBeklenenVeri - toplamVeri;

            richVeriDurumu.Clear();
            #region GENEL BİLGİLER
            richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Bold);
            richVeriDurumu.AppendText("Toplam Personel: ");
            richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Regular);
            richVeriDurumu.AppendText(sicilListesi.Count + "\n");

            richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Bold);
            richVeriDurumu.AppendText("Beklenen Veri: ");
            richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Regular);
            richVeriDurumu.AppendText($"{toplamBeklenenVeri}  ");

            richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Bold);
            richVeriDurumu.AppendText("Girilen: ");
            richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Regular);
            richVeriDurumu.AppendText($"{toplamVeri}  ");

            richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Bold);
            richVeriDurumu.AppendText("Eksik: ");
            richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Regular);
            richVeriDurumu.AppendText($"{eksik}");
            #endregion

            #region SEÇİLEN KİŞİ BİLGİSİ
            if (adSoyadBox.SelectedItem != null)
            {
                string adSoyad = ((DataRowView)adSoyadBox.SelectedItem)["Adı Soyadı"].ToString().Trim();

                SqlCommand tekilCmd = new SqlCommand(
    @"SELECT TOP 1 SicilNo, IseGirisTarihi, IstenCikisTarihi 
             FROM Siciller 
             WHERE Ad + ' ' + Soyad = @AdSoyad AND Firma=@Firma AND Isyeri=@Isyeri", db.GetConnection());
                tekilCmd.Parameters.AddWithValue("@AdSoyad", adSoyad);
                tekilCmd.Parameters.AddWithValue("@Firma", firmaId);
                tekilCmd.Parameters.AddWithValue("@Isyeri", isyeriId);
                SqlDataReader tReader = tekilCmd.ExecuteReader();
                if (tReader.Read())
                {
                    string sicilNo = tReader["SicilNo"].ToString();

                    DateTime iseGiris = Convert.ToDateTime(tReader["IseGirisTarihi"]);
                    DateTime? istenCikis = tReader["IstenCikisTarihi"] != DBNull.Value
                        ? Convert.ToDateTime(tReader["IstenCikisTarihi"])
                        : (DateTime?)null;
                    tReader.Close();

                    if (iseGiris <= ayBitis)
                    {
                        DateTime baslangic = (iseGiris > ayBaslangic) ? iseGiris : ayBaslangic;
                        DateTime bitis = (istenCikis != null && istenCikis < ayBitis) ? istenCikis.Value : ayBitis;

                        if (bitis < baslangic)
                            return;

                        int gunSayisi = (bitis - baslangic).Days + 1;

                        SqlCommand veriCmd = new SqlCommand(
    @"SELECT COUNT(DISTINCT CAST(Tarih AS DATE)) 
             FROM VeriGirisleri 
             WHERE SicilNo = @SicilNo AND Tarih BETWEEN @Baslangic AND @Bitis", db.GetConnection());

                        veriCmd.Parameters.AddWithValue("@SicilNo", sicilNo);
                        veriCmd.Parameters.AddWithValue("@Baslangic", ayBaslangic);
                        veriCmd.Parameters.AddWithValue("@Bitis", ayBitis);


                        int girilen = (int)veriCmd.ExecuteScalar();
                        int eksikKisi = gunSayisi - girilen;

                        richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Bold);
                        richVeriDurumu.AppendText("\nSeçilen Kişi: ");
                        richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Regular);
                        richVeriDurumu.AppendText(adSoyad + "\n");

                        richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Bold);
                        richVeriDurumu.AppendText("Beklenen: ");
                        richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Regular);
                        richVeriDurumu.AppendText($"{gunSayisi}  ");

                        richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Bold);
                        richVeriDurumu.AppendText("Girilen: ");
                        richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Regular);
                        richVeriDurumu.AppendText($"{girilen}  ");

                        richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Bold);
                        richVeriDurumu.AppendText("Eksik: ");
                        richVeriDurumu.SelectionFont = new Font("Segoe UI", 10F, FontStyle.Regular);
                        richVeriDurumu.AppendText($"{eksikKisi}");
                    }
                    else
                    {
                        tReader.Close();
                    }
                }
            }
            #endregion
            db.CloseConnection();
        }
        #endregion

        #region Rapor Oluşturma Checkbox'ı Tıklanınca Olanlar
        private void radioRaporOlusturmaModu_CheckedChanged(object sender, EventArgs e)
        {
            if (radioRaporOlusturmaModu.Checked)
            {
                int firmaId = Convert.ToInt32(firmaBox.SelectedValue);
                int isyeriId = Convert.ToInt32(isyeriBox.SelectedValue);
                raporlamaFormu raporForm = new raporlamaFormu(this, firmaId, isyeriId);
                Logger.LogKaydiEkle(aktifKullanici, "RAPOR EKRANINA GEÇİLDİ");
                raporForm.Show();
                this.Hide();
            }
        }
        #endregion

        #region Ay Seçimi Combobox'ı Seçenek Değişince Olanlar
        private void aySecimiBox_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (aySecimiBox.SelectedItem == null) return;
            string secilen = aySecimiBox.SelectedItem.ToString();
            DateTime bugun = DateTime.Today;
            int secilenAy = DateTime.ParseExact("01 " + secilen, "dd MMMM yyyy", CultureInfo.GetCultureInfo("tr-TR")).Month;
            int secilenYil = DateTime.ParseExact("01 " + secilen, "dd MMMM yyyy", CultureInfo.GetCultureInfo("tr-TR")).Year;
            mevcutAy = secilenAy;
            mevcutYil = secilenYil;
            isyeriBox_SelectedIndexChanged(isyeriBox, EventArgs.Empty);
            GunSayisiniKontrolEt();
            ButonRenkleriGuncelle();
            VerileriYukle();
            VeriDurumuGoster();
            IseGirisTarihiIcinButonlariKisitla();
            if (aktifKullanici == "BERİL ÖZTÜRK" || aktifKullanici == "MERVAN DEMİR" || aktifKullanici == "ADMIN")
            {
                kaydetButonu.Enabled = true;
                temizleButonu.Enabled = true;
                puantajOlusturButonu.Enabled = true;
                return;
            }
            DateTime aktifAySonu = new DateTime(secilenYil, secilenAy, DateTime.DaysInMonth(secilenYil, secilenAy));
            int ekKayitGun = EkKayitGunDegeriniGetir();
            DateTime izinBitisTarihi = aktifAySonu.AddDays(ekKayitGun);
            if (secilenYil == bugun.Year && secilenAy == bugun.Month)
            {
                kaydetButonu.Enabled = true;
                temizleButonu.Enabled = true;
                puantajOlusturButonu.Enabled = true;
            }
            else if ((secilenYil == bugun.Year && secilenAy == bugun.Month - 1) ||
                     (secilenYil == bugun.Year - 1 && bugun.Month == 1 && secilenAy == 12))
            {
                if (bugun <= izinBitisTarihi)
                {
                    kaydetButonu.Enabled = true;
                    temizleButonu.Enabled = true;
                    puantajOlusturButonu.Enabled = true;
                }
                else
                {
                    kaydetButonu.Enabled = false;
                    temizleButonu.Enabled = false;
                    puantajOlusturButonu.Enabled = false;
                }
            }
            else
            {
                kaydetButonu.Enabled = false;
                temizleButonu.Enabled = false;
                puantajOlusturButonu.Enabled = false;
            }
            if (isyeriBox.SelectedValue == null || isyeriBox.SelectedValue is DataRowView) return;
            int isyeriId = Convert.ToInt32(((DataRowView)isyeriBox.SelectedItem)["IsyeriId"]);
            int firmaId = Convert.ToInt32(firmaBox.SelectedValue);
            DateTime seciliAy = DateTime.Today;
            if (aySecimiBox.SelectedItem != null)
            {
                seciliAy = DateTime.ParseExact("01 " + aySecimiBox.SelectedItem.ToString(), "dd MMMM yyyy", new CultureInfo("tr-TR"));
            }
            string ayIlkGunu = seciliAy.ToString("yyyy-MM-dd");
            string aySonGunu = new DateTime(seciliAy.Year, seciliAy.Month, DateTime.DaysInMonth(seciliAy.Year, seciliAy.Month)).ToString("yyyy-MM-dd");
            string sql = $"SELECT DISTINCT S.SicilNo AS [Sicil No], " +
                $"\r\nS.Ad + ' ' + S.Soyad AS [Adı Soyadı]" +
                $"\r\nFROM Siciller S" +
                $"\r\nINNER JOIN HadokenTable H ON S.Firma = H.FirmaId AND S.Isyeri = H.IsyeriId" +
                $"\r\nWHERE H.UserId = {aktifKullaniciId}" +
                $"\r\n  AND S.Firma = {firmaId}" +
                $"\r\n  AND S.Isyeri = {isyeriId}" +
                $"\r\n  AND S.IseGirisTarihi <= '{aySonGunu}'" +
                $"\r\n  AND (S.IstenCikisTarihi IS NULL OR S.IstenCikisTarihi >= '{ayIlkGunu}')" +
                $"\r\nORDER BY [Adı Soyadı]";
            DataTable dtPersonel = db.ExecuteDataTable(sql);
            adSoyadBox.DataSource = dtPersonel;
            adSoyadBox.DisplayMember = "Adı Soyadı";
            adSoyadBox.ValueMember = "Sicil No";
            GunButonlariAyIcineGoreSinirla();
        }
        #endregion

        #region Ay Seçimi Combobox'ı Veri Doldurma Metodu
        private void AySecimleriniYukle()
        {
            aySecimiBox.Items.Clear();
            DateTime baslangic = new DateTime(2025, 1, 1);
            DateTime bugun = DateTime.Now;

            while (baslangic <= bugun)
            {
                string ayYil = baslangic.ToString("MMMM yyyy", new CultureInfo("tr-TR"));
                aySecimiBox.Items.Add(ayYil);

                baslangic = baslangic.AddMonths(1);
            }
            aySecimiBox.SelectedItem = bugun.ToString("MMMM yyyy", new CultureInfo("tr-TR"));
        }

        #endregion

        #region Ek Kayıt Ayarla Butonuna Tıklanınca Olanlar
        private void btnEkKayitAyarla_Click(object sender, EventArgs e)
        {
            if (int.TryParse(ekKayitGunuBox.Text, out int yeniDeger))
            {
                using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
                {
                    conn.Open();
                    SqlCommand cmd = new SqlCommand("UPDATE SistemAyarlar SET AyarDegeri = @deger WHERE AyarAdi = 'EkKayitGun'", conn);
                    cmd.Parameters.AddWithValue("@deger", yeniDeger);
                    cmd.ExecuteNonQuery();
                }

                MessageBox.Show($"Ek kayıt gün sayısı güncellendi.\nEk Kayıt Süresi:{yeniDeger}", "Bilgi");
            }
            else
            {
                MessageBox.Show("Lütfen geçerli bir sayı girin.", "Uyarı");
            }
        }
        #endregion

        #region Program Başladığında Veritabanındaki Ek Kayıt Süresini Gösteren Metot
        private int EkKayitGunDegeriniGetir()
        {
            int varsayilanDeger = 3;

            using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("SELECT AyarDegeri FROM SistemAyarlar WHERE AyarAdi = 'EkKayitGun'", conn);
                object sonuc = cmd.ExecuteScalar();

                if (sonuc != null && int.TryParse(sonuc.ToString(), out int sonucDeger))
                {
                    return sonucDeger;
                }
            }

            return varsayilanDeger;
        }
        #endregion

        #region Sınırlama Ayarına Göre Butonları Kapatan Metot
        private void GunButonlariAyIcineGoreSinirla()
        {
            DateTime bugun = DateTime.Today;

            if (mevcutYil == bugun.Year && mevcutAy == bugun.Month)
            {
                int maxGun = DateTime.DaysInMonth(mevcutYil, mevcutAy);
                for (int i = 1; i <= maxGun; i++)
                {
                    Button btn = this.Controls.Find("gun" + i, true).FirstOrDefault() as Button;

                    if (btn != null)
                    {
                        DateTime gunTarihi = new DateTime(mevcutYil, mevcutAy, i);

                        bool ayIcindekiAraliktaMi = i >= ayIciBaslangicGunu && i <= ayIciBitisGunu;
                        bool iseGirisSonrasiMi = gunTarihi >= aktifPersonelIseGirisTarihi;

                        if (ayIcindekiAraliktaMi && iseGirisSonrasiMi)
                        {
                            btn.Enabled = true;
                            if (btn.BackColor == Color.LightGray)
                                btn.BackColor = Color.White;
                        }
                        else
                        {
                            btn.Enabled = false;
                            btn.BackColor = Color.LightGray;
                        }
                    }
                }
            }
        }
        #endregion

        #region Sicil Güncelleme Butonuna Tıklanınca Olanlar
        private void btnSicilGuncelle_Click(object sender, EventArgs e)
        {
            try
            {
                OpenFileDialog ofd = new OpenFileDialog { Filter = "Excel Dosyası|*.xlsx" };
                if (ofd.ShowDialog() != DialogResult.OK) return;

                string excelPath = ofd.FileName;
                if (!File.Exists(excelPath))
                {
                    MessageBox.Show("❌ Excel dosyası bulunamadı!");
                    return;
                }

                ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
                var kayitlar = new List<object>();

                using (ExcelPackage package = new ExcelPackage(new FileInfo(excelPath)))
                {
                    ExcelWorksheet ws = package.Workbook.Worksheets[0];
                    int rowCount = ws.Dimension.Rows;

                    for (int row = 2; row <= rowCount; row++)
                    {
                        var sicilNo = ws.Cells[row, 1].Value?.ToString()?.Trim() ?? "";
                        var tcKimlikNo = ws.Cells[row, 2].Value?.ToString()?.Trim() ?? "";
                        var ad = ws.Cells[row, 3].Value?.ToString()?.Trim() ?? "";
                        var soyad = ws.Cells[row, 4].Value?.ToString()?.Trim() ?? "";
                        var firma = ws.Cells[row, 5].Value?.ToString()?.Trim() ?? "";
                        var bolum = ws.Cells[row, 6].Value?.ToString()?.Trim() ?? "";
                        var isyeri = ws.Cells[row, 7].Value?.ToString()?.Trim() ?? "";
                        var iseGiris = ws.Cells[row, 8].Value as DateTime?;
                        var istenCikis = ws.Cells[row, 9].Value as DateTime?;
                        var ulasim = ws.Cells[row, 10].Value?.ToString()?.Trim() ?? "";
                        var yemek = ws.Cells[row, 11].Value?.ToString()?.Trim() ?? "";
                        var dokPersoneli = ws.Cells[row, 12].Value?.ToString()?.Trim() ?? "0";

                        if (!string.IsNullOrEmpty(sicilNo) && !string.IsNullOrEmpty(tcKimlikNo))
                        {
                            kayitlar.Add(new
                            {
                                SicilNo = sicilNo,
                                TcKimlikNo = tcKimlikNo,
                                Ad = ad,
                                Soyad = soyad,
                                Firma = firma,
                                Bolum = bolum,
                                Isyeri = isyeri,
                                IseGiris = iseGiris,
                                IstenCikis = istenCikis,
                                Ulasim = ulasim,
                                Yemek = yemek,
                                DokPersoneli = dokPersoneli
                            });
                        }
                    }
                }

                if (kayitlar.Count == 0)
                {
                    MessageBox.Show("❌ Geçerli kayıt bulunamadı!");
                    return;
                }

                string connStr = "Server=192.168.0.23\\SQLEXPRESS01;Database=LogoDataCollector;User Id=sa;Password=Pdks1234!*;";

                using (SqlConnection conn = new SqlConnection(connStr))
                {
                    conn.Open();
                    using (SqlCommand cmd = new SqlCommand("TRUNCATE TABLE Siciller", conn))
                    {
                        cmd.ExecuteNonQuery();
                    }

                    int eklenenKayit = 0;
                    foreach (dynamic kayit in kayitlar)
                    {
                        try
                        {
                            string sql = @"INSERT INTO Siciller 
                        (SicilNo, TcKimlikNo, Ad, Soyad, Firma, Bolum, Isyeri, IseGirisTarihi, IstenCikisTarihi, UlasimYardimiTL, YemekYardimiTL, DokPersoneliMi)
                        VALUES 
                        (@SicilNo, @TcKimlikNo, @Ad, @Soyad, @Firma, @Bolum, @Isyeri, @IseGiris, @IstenCikis, @Ulasim, @Yemek, @DokPersoneli)";
                            using (SqlCommand cmd = new SqlCommand(sql, conn))
                            {
                                cmd.Parameters.AddWithValue("@SicilNo", kayit.SicilNo ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@TcKimlikNo", kayit.TcKimlikNo ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@Ad", kayit.Ad ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@Soyad", kayit.Soyad ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@Firma", kayit.Firma ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@Bolum", kayit.Bolum ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@Isyeri", kayit.Isyeri ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@IseGiris", kayit.IseGiris ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@IstenCikis", kayit.IstenCikis ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@Ulasim", kayit.Ulasim ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@Yemek", kayit.Yemek ?? (object)DBNull.Value);
                                cmd.Parameters.AddWithValue("@DokPersoneli", kayit.DokPersoneli ?? (object)DBNull.Value);
                                cmd.ExecuteNonQuery();
                                eklenenKayit++;
                            }
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show($"Kayıt eklenirken hata: {ex.Message}");
                            break;
                        }
                    }
                    MessageBox.Show($"✅ İşlem tamamlandı!\n\nEklenen kayıt: {eklenenKayit}/{kayitlar.Count}");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"❌ Hata: {ex.Message}\n\nDetay: {ex.StackTrace}");
            }
        }
        #endregion

        #region Ayı Sınırlama Butonuna Tıklanınca Olanlar
        private void ayiSinirlamaButonu_Click(object sender, EventArgs e)
        {
            int baslangic = (int)baslangicGunBox.Value;
            int bitis = (int)bitisGunBox.Value;

            if (baslangic > bitis)
            {
                MessageBox.Show("Başlangıç günü, bitiş gününden büyük olamaz.", "Hatalı Giriş", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            ayIciBaslangicGunu = baslangic;
            ayIciBitisGunu = bitis;

            try
            {
                using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
                {
                    conn.Open();

                    SqlCommand guncelle1 = new SqlCommand("UPDATE SistemAyarlar SET AyarDegeri = @deger WHERE AyarAdi = 'AyiciBaslangicGun'", conn);
                    guncelle1.Parameters.AddWithValue("@deger", ayIciBaslangicGunu);
                    guncelle1.ExecuteNonQuery();

                    SqlCommand guncelle2 = new SqlCommand("UPDATE SistemAyarlar SET AyarDegeri = @deger WHERE AyarAdi = 'AyiciBitisGun'", conn);
                    guncelle2.Parameters.AddWithValue("@deger", ayIciBitisGunu);
                    guncelle2.ExecuteNonQuery();
                }

                GunButonlariAyIcineGoreSinirla();
                Logger.LogKaydiEkle(aktifKullanici, $"GÜN ARALIĞI GÜNCELLENDİ → Yeni Aralık: {ayIciBaslangicGunu}.gün - {ayIciBitisGunu}.gün");
                MessageBox.Show("Gün aralığı başarıyla güncellendi.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Gün aralığı güncellenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        #endregion

        #region Veritabanından Kayıtlı Sınırlama Yapılmış Gün Aralığı Başlangıcı Verisini Getiren Metot
        private int AyiciBaslangicGunGetir()
        {
            using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("SELECT AyarDegeri FROM SistemAyarlar WHERE AyarAdi = 'AyiciBaslangicGun'", conn);
                object sonuc = cmd.ExecuteScalar();
                return sonuc != null && int.TryParse(sonuc.ToString(), out int deger) ? deger : 1;
            }
        }
        #endregion

        #region Veritabanından Kayıtlı Sınırlama Yapılmış Gün Aralığı Bitişi Verisini Getiren Metot
        private int AyiciBitisGunGetir()
        {
            using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("SELECT AyarDegeri FROM SistemAyarlar WHERE AyarAdi = 'AyiciBitisGun'", conn);
                object sonuc = cmd.ExecuteScalar();
                return sonuc != null && int.TryParse(sonuc.ToString(), out int deger) ? deger : 31;
            }
        }
        #endregion

        #region Raporlu Gün ve NG'ye Aktarılacak Rapordan Gelen Sayıyı Bulan Tuple(Demet) Metot
        public (int raporGunSayisi, int ngGunSayisi) RaporGunVeNGyeYazilacakGunHesapla(List<DateTime> tarihler)
        {
            if (tarihler == null || tarihler.Count == 0)
                return (0, 0);

            tarihler = tarihler.OrderBy(t => t).ToList();

            List<List<DateTime>> gruplar = new List<List<DateTime>>();
            List<DateTime> mevcutGrup = new List<DateTime> { tarihler[0] };

            for (int i = 1; i < tarihler.Count; i++)
            {
                if ((tarihler[i] - tarihler[i - 1]).TotalDays == 1)
                {
                    mevcutGrup.Add(tarihler[i]);
                }
                else
                {
                    gruplar.Add(mevcutGrup);
                    mevcutGrup = new List<DateTime> { tarihler[i] };
                }
            }

            gruplar.Add(mevcutGrup);

            int toplamGun = gruplar.Sum(g => g.Count);

            if (toplamGun <= 2)
            {
                return (0, toplamGun);
            }
            else
            {
                int raporGun = 0;
                int ngGun = 0;

                if (gruplar.Count == 1)
                {
                    ngGun = Math.Min(2, gruplar[0].Count);
                    raporGun = Math.Max(gruplar[0].Count - 2, 0);
                }
                else
                {
                    foreach (var grup in gruplar)
                    {
                        int adet = grup.Count;
                        ngGun += Math.Min(adet, 2);
                        raporGun += Math.Max(adet - 2, 0);
                    }
                }
                return (raporGun, ngGun);
            }
        }
        #endregion

        #region Personelin İşe Giriş Tarihine Göre Veri Girişini Kısıtlayan Metot
        private void IseGirisTarihiIcinButonlariKisitla()
        {
            if (string.IsNullOrWhiteSpace(sicilNoLabel.Text)) return;
            DateTime iseGiris = DateTime.MinValue;
            DateTime istenCikis = DateTime.MaxValue;
            using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("SELECT IseGirisTarihi, IstenCikisTarihi FROM Siciller WHERE SicilNo = @SicilNo", conn);
                cmd.Parameters.AddWithValue("@SicilNo", sicilNoLabel.Text);
                SqlDataReader reader = cmd.ExecuteReader();
                if (reader.Read())
                {
                    DateTime.TryParse(reader["IseGirisTarihi"]?.ToString(), out iseGiris);
                    if (reader["IstenCikisTarihi"] != DBNull.Value)
                        DateTime.TryParse(reader["IstenCikisTarihi"].ToString(), out istenCikis);
                }
            }
            int gunSayisi = DateTime.DaysInMonth(mevcutYil, mevcutAy);
            for (int i = 1; i <= 31; i++)
            {
                Button btn = this.Controls.Find("gun" + i, true).FirstOrDefault() as Button;
                if (btn == null) continue;

                if (i > gunSayisi)
                {
                    btn.Enabled = false;
                    btn.BackColor = Color.LightGray;
                    continue;
                }

                DateTime gunTarihi = new DateTime(mevcutYil, mevcutAy, i);

                if (gunTarihi < iseGiris.Date || gunTarihi > istenCikis.Date)
                {
                    btn.Enabled = false;
                    btn.BackColor = Color.LightGray;
                }
                else
                {
                    btn.Enabled = true;
                }
            }
        }

        #endregion

        #region Firma Seçimi Combobox'ı Seçenek Değişiminde Olanlar
        private void firmaBox_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (firmaBox.SelectedValue == null || firmaBox.SelectedValue is DataRowView) return;
            int firmaId = Convert.ToInt32(((DataRowView)firmaBox.SelectedItem)["FirmaId"]);
            DataTable dtIsyerleri = db.ExecuteDataTable($"SELECT FI.IsyeriId, FI.Isyeri" +
                $"\r\n        FROM HadokenTable H" +
                $"\r\n        INNER JOIN FirmaIsyeri FI ON H.FirmaId = FI.FirmaId AND H.IsyeriId = FI.IsyeriId" +
                $"\r\n        WHERE H.UserId = {aktifKullaniciId} AND H.FirmaId = {firmaId}");
            isyeriBox.DataSource = dtIsyerleri;
            isyeriBox.DisplayMember = "Isyeri";
            isyeriBox.ValueMember = "IsyeriId";
            GunButonlariAyIcineGoreSinirla();
        }
        #endregion

        #region İşyeri Seçimi Combobox'ı Seçenek Değişiminde Olanlar
        private void isyeriBox_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (isyeriBox.SelectedValue == null || isyeriBox.SelectedValue is DataRowView) return;
            int isyeriId = Convert.ToInt32(((DataRowView)isyeriBox.SelectedItem)["IsyeriId"]);
            int firmaId = Convert.ToInt32(firmaBox.SelectedValue);
            DateTime seciliAy = DateTime.Today;
            if (aySecimiBox.SelectedItem != null)
            {
                seciliAy = DateTime.ParseExact("01 " + aySecimiBox.SelectedItem.ToString(), "dd MMMM yyyy", new CultureInfo("tr-TR"));
            }
            string ayIlkGunu = seciliAy.ToString("yyyy-MM-dd");
            string aySonGunu = seciliAy.AddMonths(1).AddDays(-1).ToString("yyyy-MM-dd");
            string sql = $"SELECT DISTINCT S.SicilNo AS [Sicil No]," +
                $"\r\nS.Ad + ' ' + S.Soyad AS [Adı Soyadı] FROM Siciller S " +
                $"\r\nINNER JOIN HadokenTable H ON S.Firma = H.FirmaId AND S.Isyeri = H.IsyeriId" +
                $"\r\nWHERE H.UserId = {aktifKullaniciId} " +
                $"\r\nAND S.Firma = {firmaId} " +
                $"\r\nAND S.Isyeri = {isyeriId} " +
                $"\r\nAND S.IseGirisTarihi <= '{aySonGunu}' " +
                $"\r\nAND (S.IstenCikisTarihi IS NULL OR S.IstenCikisTarihi >= '{ayIlkGunu}')" +
                $"\r\nORDER BY [Adı Soyadı]";
            DataTable dtPersonel = db.ExecuteDataTable(sql);
            adSoyadBox.DataSource = dtPersonel;
            adSoyadBox.DisplayMember = "Adı Soyadı";
            adSoyadBox.ValueMember = "Sicil No";
            GunButonlariAyIcineGoreSinirla();
        }
        #endregion

        #region Firma Combobox'ını Dolduran Metot
        private DataTable firmaBoxDoldur()
        {
            db = new DBManager();
            DataTable dt = db.ExecuteDataTable($"SELECT DISTINCT F.FirmaId, F.FirmaIsim" +
                $"\r\n    FROM HadokenTable H" +
                $"\r\n    INNER JOIN Firmalar F ON H.FirmaId = F.FirmaId" +
                $"\r\n    WHERE H.UserId = {aktifKullaniciId}");
            return dt;
        }
        #endregion

        #region Recursive Komponent Temizleme ve Aktif Etme Metodu
        private void TemizleVePasifYap(Control control)
        {
            foreach (Control ctrl in control.Controls)
            {
                if (ctrl is TextBox txt && calismaTipiToTextBox.ContainsValue(txt.Name))
                {
                    txt.Clear();
                    txt.Enabled = false;
                    txt.ReadOnly = true;
                }
                else if (ctrl.HasChildren)
                {
                    TemizleVePasifYap(ctrl);
                }
            }
        }
        #endregion

        #region Paneller İçinde Textbox Tarayan Metot(Responsive Tasarım Sebebiyle)
        private IEnumerable<TextBox> TumTextBoxlariBul(Control parent)
        {
            foreach (Control ctrl in parent.Controls)
            {
                if (ctrl is TextBox txt)
                    yield return txt;

                foreach (var child in TumTextBoxlariBul(ctrl))
                    yield return child;
            }
        }
        #endregion

        #region Denkleştirme ve Yardımcı Metotları
        #region Denkleştirme Ana Metotu
        private void DenklestirmeYap(DataTable tablo)
        {
            var tcGruplari = tablo.AsEnumerable()
                .GroupBy(r => GetTcKimlikNo(r["Sicil Numarası"].ToString()))
                .ToList();

            DateTime seciliTarih = DateTime.ParseExact("01 " + aySecimiBox.SelectedItem.ToString(), "dd MMMM yyyy", new CultureInfo("tr-TR"));
            int ayGunSayisi = DateTime.DaysInMonth(seciliTarih.Year, seciliTarih.Month);
            foreach (var grup in tcGruplari)
            {
                if (string.IsNullOrEmpty(grup.Key)) continue;
                //if (grup.Count() < 2) continue;

                int toplamGun = grup.Sum(r =>
                {
                    decimal normalSaat = GetNumericValue(r["Normal(Saat)"]);
                    int normalGun = (int)Math.Floor(normalSaat / 7.5m);

                    int htGun = GetSafeInt(r, "Hafta Tatili(Gün)");
                    int yiGun = GetSafeInt(r, "Ücretli İzin(Gün)");
                    int rtGun = GetSafeInt(r, "Resmi Tatil(Gün)");

                    return normalGun + htGun + yiGun + rtGun;
                });

                if (toplamGun != ayGunSayisi) continue;

                DataRow ngMax = grup.OrderByDescending(r => GetNumericValue(r["Normal(Saat)"])).FirstOrDefault();
                DataRow htMax = grup.OrderByDescending(r => GetSafeInt(r, "Hafta Tatili(Gün)")).FirstOrDefault();
                DataRow yiMax = grup.OrderByDescending(r => GetSafeInt(r, "Ücretli İzin(Gün)")).FirstOrDefault();

                if (ngMax == null || htMax == null || yiMax == null) continue;

                if (GetNumericValue(ngMax["Normal(Saat)"]) >= 7.5m)
                {
                    Uygula_Duzenleme(ngMax, "Normal(Saat)", ayGunSayisi);
                }
                else if (GetSafeInt(htMax, "Hafta Tatili(Gün)") >= 1)
                {
                    Uygula_Duzenleme(htMax, "Hafta Tatili(Gün)", ayGunSayisi);
                }
                else if (GetSafeInt(yiMax, "Ücretli İzin(Gün)") >= 1)
                {
                    Uygula_Duzenleme(yiMax, "Ücretli İzin(Gün)", ayGunSayisi);
                }
            }
        }
        #endregion

        #region Sayısal Değer Çevirici
        private decimal GetNumericValue(object val)
        {
            if (val == null || val == DBNull.Value) return 0;

            string str = val.ToString().Trim();

            if (!Regex.IsMatch(str, @"\d"))
                return 0;

            str = Regex.Match(str, @"[\d\.,]+").Value.Replace(",", ".");

            if (decimal.TryParse(str, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal result))
                return result;

            return 0;
        }
        #endregion

        #region Integer(Tam Sayı) Çevirici
        private int GetSafeInt(DataRow r, string column)
        {
            if (!r.Table.Columns.Contains(column) || r[column] == DBNull.Value) return 0;
            int.TryParse(r[column].ToString(), out int result);
            return result;
        }
        #endregion

        #region Denkleştirme Uygulayıcı Metot
        private void Uygula_Duzenleme(DataRow row, string sutun, int ayGun)
        {
            if (sutun == "Normal(Saat)")
            {
                if (ayGun == 28) row[sutun] = Convert.ToDecimal(row[sutun]) + 15;
                else if (ayGun == 29) row[sutun] = Convert.ToDecimal(row[sutun]) + 7.5m;
                else if (ayGun == 30) row[sutun] = Convert.ToDecimal(row[sutun]);
                else row[sutun] = Convert.ToDecimal(row[sutun]) - 7.5m;
            }
            else
            {
                int mevcut = Convert.ToInt32(row[sutun]);
                int duzelt = (ayGun == 28) ? 2 : (ayGun == 29) ? 1 : (ayGun == 30) ? 0 : -1;
                row[sutun] = mevcut + duzelt;
            }
        }
        #endregion

        #region Sicillerin TC Kimlik Nosunu Bulan Metot
        private string GetTcKimlikNo(string sicilNo)
        {
            using (SqlConnection conn = new SqlConnection(ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString))
            {
                conn.Open();
                using (SqlCommand cmd = new SqlCommand("SELECT TcKimlikNo FROM Siciller WHERE SicilNo=@SicilNo", conn))
                {
                    cmd.Parameters.AddWithValue("@SicilNo", sicilNo);
                    object result = cmd.ExecuteScalar();
                    return result?.ToString();
                }
            }
        }
        #endregion
        #endregion
    }
}