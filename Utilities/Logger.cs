using System;
using System.Data.SqlClient;
using System.Net;
using System.Configuration;

namespace LogoPuantageOperator.Utilities
{
    public static class Logger
    {
        public static void LogKaydiEkle(string kullaniciAdi, string islem)
        {
            string ipAdres = GetLocalIPAddress();
            string bilgisayarAdi = Environment.MachineName;

            string connStr = ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString;
            using (SqlConnection con = new SqlConnection(connStr))
            {
                string sorgu = @"INSERT INTO LogKayitlari (KullaniciAdi, YapilanIslem, IpAdres, BilgisayarAdi) 
                         VALUES (@kullaniciAdi, @islem, @ipAdres, @bilgisayarAdi)";
                using (SqlCommand cmd = new SqlCommand(sorgu, con))
                {
                    cmd.Parameters.AddWithValue("@kullaniciAdi", kullaniciAdi);
                    cmd.Parameters.AddWithValue("@islem", islem);
                    cmd.Parameters.AddWithValue("@ipAdres", ipAdres);
                    cmd.Parameters.AddWithValue("@bilgisayarAdi", bilgisayarAdi);
                    con.Open();
                    cmd.ExecuteNonQuery();
                }
            }
        }

        public static string GetLocalIPAddress()
        {
            string localIP = "";
            var host = Dns.GetHostEntry(Dns.GetHostName());
            foreach (var ip in host.AddressList)
            {
                if (ip.AddressFamily == System.Net.Sockets.AddressFamily.InterNetwork)
                {
                    localIP = ip.ToString();
                    break;
                }
            }
            return localIP;
        }

    }
}
