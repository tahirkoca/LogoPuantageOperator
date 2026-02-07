using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

using LogoPuantageOperator.DataAccess;
using LogoPuantageOperator.Models;
using LogoPuantageOperator.Utilities;

namespace LogoPuantageOperator.Forms
{
    public partial class oturumFormu : Form
    {
        #region Başlangıçta Tanımlanan Değişkenler
        DBManager db;
        List<Users> kullaniciListesi = new List<Users>();
        #endregion

        #region Oturum Formu Nesnesi Oluşma Anında Yaşananlar
        public oturumFormu()
        {
            InitializeComponent();
            this.KeyPreview = true;
            this.KeyDown += oturumFormu_KeyDown;
        }
        #endregion

        #region Giriş Klavye Kısayolu(Enter ile Giriş)
        private void oturumFormu_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                girisButonu.PerformClick();
            }
        }
        #endregion

        #region Oturum Formu İlk Yüklendiğinde Olanlar
        private void oturumFormu_Load(object sender, EventArgs e)
        {
            infoLabel.Text = $"{DateTime.Now.Year} Ⓒ Cey Holding\nDeveloped by ERP and Software Department";
            this.BackColor = Color.FromArgb(234, 239, 245);
            girisButonu.BackColor = Color.FromArgb(72, 100, 140);
            db = new DBManager();
            db.OpenConnection();
            string query = "SELECT * FROM Kullanicilar ORDER BY Kullanici";

            using (SqlDataReader reader = db.ExecuteQuery(query))
            {
                while (reader.Read())
                {
                    kullaniciListesi.Add(new Users
                    {
                        Id = reader.GetInt32(0),
                        userName = reader.GetString(1),
                        password = reader.GetString(2),
                        email = reader.GetString(3)
                    });
                }
                reader.Close();
            }
            db.CloseConnection();
            kullaniciAdiBox.DataSource = kullaniciListesi;
            kullaniciAdiBox.DisplayMember = "userName";
            kullaniciAdiBox.ValueMember = "Id";
        }
        #endregion

        #region Giriş Butonuna Tıklanınca Olanlar
        private void girisButonu_Click(object sender, EventArgs e)
        {
            int kullaniciId = Convert.ToInt32(kullaniciAdiBox.SelectedValue);
            try
            {
                string enteredUsername = kullaniciAdiBox.Text;
                string enteredPassword = sifreBox.Text;
                bool isValidUser = Users.ValidateUser(enteredUsername, enteredPassword, kullaniciListesi);
                if (isValidUser)
                {
                    string kullaniciAdi = kullaniciAdiBox.Text;
                    veriIslemeFormu veriGirisEkrani = new veriIslemeFormu(kullaniciId, kullaniciAdi);
                    veriGirisEkrani.Show();
                    this.Hide();
                    Logger.LogKaydiEkle(kullaniciAdiBox.Text.Trim(), "SİSTEME GİRİŞ YAPTI");
                }
                else
                {
                    MessageBox.Show("Hatalı kullanıcı adı veya şifre!Lütfen yeniden deneyiniz", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
            }
        }
        #endregion

        #region Kullanıcı Adı Combobox'ındaki Seçim Değiştiğinde Olanlar
        private void kullaniciAdiBox_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
        #endregion

        #region Şifre Göster Checkbox'ına Tıklanınca Olanlar
        private void sifreGoster_CheckedChanged(object sender, EventArgs e)
        {
            if (sifreGoster.Checked)
            {
                sifreBox.PasswordChar = '\0';
            }
            else
            {
                sifreBox.PasswordChar = '*';
            }
        }
        #endregion

        #region Oturum Formu Kapat Tuşuna Basınca Olanlar
        private void oturumFormu_FormClosing(object sender, FormClosingEventArgs e)
        {
            Application.Exit();
        }
        #endregion
    }
}
