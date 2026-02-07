using System;
using System.Data.SqlClient;
using System.Data;
using System.Configuration;

namespace LogoPuantageOperator.DataAccess
{
    public class DBManager
    {
        #region DBManager Nesnesini Oluşturan Yapıcı(Constructor) Metod
        public DBManager()
        {
            string connStr = ConfigurationManager.ConnectionStrings["LogoContext"].ConnectionString;
            connection = new SqlConnection(connStr);
        }
        #endregion

        #region Nesnenin Temel Tanımlamaları
        private SqlConnection connection;
        #endregion

        #region Bağlantı Açma Metodu
        public void OpenConnection()
        {
            if (connection.State == System.Data.ConnectionState.Closed)
                connection.Open();
        }
        #endregion

        #region Bağlantı Kapama Metodu
        public void CloseConnection()
        {
            if (connection.State == System.Data.ConnectionState.Open)
                connection.Close();
        }
        #endregion

        #region Sorgu Okuyan Temel Metod
        public SqlDataReader ExecuteQuery(string query)
        {
            SqlCommand cmd = new SqlCommand(query, connection);
            return cmd.ExecuteReader();
        }
        #endregion

        #region Sorgu Çalıştırma(INSERT, UPDATE, DELETE)
        public int ExecuteNonQuery(string query)
        {
            SqlCommand cmd = new SqlCommand(query, connection);
            return cmd.ExecuteNonQuery();
        }
        #endregion            

        #region Sorgu Çalıştırma(SELECT)[DataTable döndürür]
        public DataTable ExecuteDataTable(string query)
        {
            DataTable dt = new DataTable();
            try
            {
                OpenConnection();
                using (SqlCommand cmd = new SqlCommand(query, connection))
                {
                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(dt);
                    }
                }
            }
            catch (Exception ex)
            {
                throw new Exception("Veri çekme hatası: " + ex.Message);
            }
            finally
            {
                CloseConnection();
            }

            return dt;
        }
        #endregion

        #region Genel Bağlantı Oluşturma Metodu
        public SqlConnection GetConnection()
        {
            return connection;
        }
        #endregion
    }
}
