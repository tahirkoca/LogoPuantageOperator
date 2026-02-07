using System.Collections.Generic;
using System.Linq;

namespace LogoPuantageOperator.Models
{
    public class Users
    {
        #region Nesnenin Tanımlamaları
        public int Id { get; set; }
        public string userName { get; set; }
        public string password { get; set; }
        public string email { get; set; }
        #endregion

        #region Girişteki Kullanıcıyı Doğrulama Metodu
        public static bool ValidateUser(string username, string password, List<Users> users)
        {
            return users.Any(u => u.userName == username && u.password == password);
        }
        #endregion
    }
}
