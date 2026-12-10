using System;
using System.Data;
using System.Data.OleDb;
using System.Security.Cryptography;
using System.Text;

namespace ZooManagementApp.DataAccess
{
    public static class SecurityHelper
    {
        public static string AktifKullanici { get; set; }
        public static string AktifRol { get; set; } // "Admin" veya "Personel"

        // SHA-256 ile parolayı geri döndürülemez özet (hash) haline getirir
        public static string ComputeSha256Hash(string rawData)
        {
            using (SHA256 sha256Hash = SHA256.Create())
            {
                byte[] bytes = sha256Hash.ComputeHash(Encoding.UTF8.GetBytes(rawData));
                StringBuilder builder = new StringBuilder();
                for (int i = 0; i < bytes.Length; i++)
                    builder.Append(bytes[i].ToString("x2"));
                return builder.ToString();
            }
        }

        // KULLANICILAR tablosu yoksa oluşturur ve varsayılan hesapları ekler
        public static void EnsureUsersTable()
        {
            try
            {
                DatabaseHelper.ExecuteScalar("SELECT COUNT(*) FROM KULLANICILAR");
            }
            catch
            {
                string createSql = @"CREATE TABLE KULLANICILAR (
                                        KullaniciID AUTOINCREMENT PRIMARY KEY,
                                        KullaniciAdi TEXT(50),
                                        SifreHash TEXT(100),
                                        Rol TEXT(30)
                                     )";
                DatabaseHelper.ExecuteNonQuery(createSql);

                string adminHash = ComputeSha256Hash("1234");
                string personelHash = ComputeSha256Hash("1234");

                DatabaseHelper.ExecuteNonQuery(
                    "INSERT INTO KULLANICILAR (KullaniciAdi, SifreHash, Rol) VALUES (?, ?, ?)",
                    new OleDbParameter("@p1", "admin"),
                    new OleDbParameter("@p2", adminHash),
                    new OleDbParameter("@p3", "Admin"));

                DatabaseHelper.ExecuteNonQuery(
                    "INSERT INTO KULLANICILAR (KullaniciAdi, SifreHash, Rol) VALUES (?, ?, ?)",
                    new OleDbParameter("@p1", "personel"),
                    new OleDbParameter("@p2", personelHash),
                    new OleDbParameter("@p3", "Personel"));
            }
        }

        public static bool GirisYap(string kullaniciAdi, string sifre)
        {
            EnsureUsersTable();
            string hash = ComputeSha256Hash(sifre);

            DataTable dt = DatabaseHelper.ExecuteQuery(
                "SELECT KullaniciAdi, Rol FROM KULLANICILAR WHERE KullaniciAdi = ? AND SifreHash = ?",
                new OleDbParameter("@p1", kullaniciAdi),
                new OleDbParameter("@p2", hash));

            if (dt.Rows.Count > 0)
            {
                AktifKullanici = dt.Rows[0]["KullaniciAdi"].ToString();
                AktifRol = dt.Rows[0]["Rol"].ToString();
                return true;
            }
            return false;
        }
    }
}