using System;
using System.Data.OleDb;
using System.IO;
using System.Windows.Forms;

namespace ZooManagementApp
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            string dbYolu = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ZooManagementSystem.accdb");

            if (!File.Exists(dbYolu))
            {
                // Boş .accdb dosyası oluşturma (ADOX COM nesnesi ile Access programı gerekmeden üretir)
                Type catType = Type.GetTypeFromProgID("ADOX.Catalog");
                dynamic cat = Activator.CreateInstance(catType);
                cat.Create($"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={dbYolu};");
                System.Runtime.InteropServices.Marshal.FinalReleaseComObject(cat);

                string connStr = $"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={dbYolu};";
                using (OleDbConnection conn = new OleDbConnection(connStr))
                {
                    conn.Open();
                    string[] komutlar = {
                        "CREATE TABLE [EGITMEN] ([KimlikNo] TEXT(11) NOT NULL, [Ad] TEXT(100), [Yas] BYTE, CONSTRAINT [PK_EGITMEN] PRIMARY KEY ([KimlikNo]))",
                        "CREATE TABLE [GOSTERI] ([GosteriNo] LONG NOT NULL, [Ad] TEXT(100), [Fiyat] CURRENCY, [Tarih] DATETIME, [Saat] DATETIME, CONSTRAINT [PK_GOSTERI] PRIMARY KEY ([GosteriNo]))",
                        "CREATE TABLE [GOSTERI_ALANI] ([AlanNo] LONG NOT NULL, [Adres] TEXT(255), [OturmaKapasitesi] LONG, CONSTRAINT [PK_GOSTERI_ALANI] PRIMARY KEY ([AlanNo]))",
                        "CREATE TABLE [HAYVAN] ([HayvanKod] TEXT(10) NOT NULL, [Ad] TEXT(100), [Irk] TEXT(80), [Cinsiyet] TEXT(10), [Yas] BYTE, [KimlikNo] TEXT(11) NOT NULL, CONSTRAINT [PK_HAYVAN] PRIMARY KEY ([HayvanKod]), CONSTRAINT [FK_HAYVAN_EGITMEN] FOREIGN KEY ([KimlikNo]) REFERENCES [EGITMEN] ([KimlikNo]))",
                        "CREATE TABLE [EGITMEN_TELEFON] ([KimlikNo] TEXT(11) NOT NULL, [TelefonNo] TEXT(20) NOT NULL, CONSTRAINT [PK_EGITMEN_TELEFON] PRIMARY KEY ([KimlikNo], [TelefonNo]), CONSTRAINT [FK_EGITMEN_TELEFON_EGITMEN] FOREIGN KEY ([KimlikNo]) REFERENCES [EGITMEN] ([KimlikNo]))",
                        "CREATE TABLE [HAYVAN_GOSTERI] ([HayvanKod] TEXT(10) NOT NULL, [GosteriNo] LONG NOT NULL, CONSTRAINT [PK_HAYVAN_GOSTERI] PRIMARY KEY ([HayvanKod], [GosteriNo]), CONSTRAINT [FK_HAYVAN_GOSTERI_HAYVAN] FOREIGN KEY ([HayvanKod]) REFERENCES [HAYVAN] ([HayvanKod]), CONSTRAINT [FK_HAYVAN_GOSTERI_GOSTERI] FOREIGN KEY ([GosteriNo]) REFERENCES [GOSTERI] ([GosteriNo]))",
                        "CREATE TABLE [EGITMEN_GOSTERI] ([KimlikNo] TEXT(11) NOT NULL, [GosteriNo] LONG NOT NULL, CONSTRAINT [PK_EGITMEN_GOSTERI] PRIMARY KEY ([KimlikNo], [GosteriNo]), CONSTRAINT [FK_EGITMEN_GOSTERI_EGITMEN] FOREIGN KEY ([KimlikNo]) REFERENCES [EGITMEN] ([KimlikNo]), CONSTRAINT [FK_EGITMEN_GOSTERI_GOSTERI] FOREIGN KEY ([GosteriNo]) REFERENCES [GOSTERI] ([GosteriNo]))",
                        "CREATE TABLE [GOSTERI_ALAN] ([GosteriNo] LONG NOT NULL, [AlanNo] LONG NOT NULL, CONSTRAINT [PK_GOSTERI_ALAN] PRIMARY KEY ([GosteriNo], [AlanNo]), CONSTRAINT [FK_GOSTERI_ALAN_GOSTERI] FOREIGN KEY ([GosteriNo]) REFERENCES [GOSTERI] ([GosteriNo]), CONSTRAINT [FK_GOSTERI_ALAN_ALAN] FOREIGN KEY ([AlanNo]) REFERENCES [GOSTERI_ALANI] ([AlanNo]))",

                        "INSERT INTO [EGITMEN] VALUES ('00000000001', 'Deniz Kaya', 31)",
                        "INSERT INTO [EGITMEN] VALUES ('00000000002', 'Ece Demir', 28)",
                        "INSERT INTO [EGITMEN] VALUES ('00000000003', 'Arda Yılmaz', 36)",
                        "INSERT INTO [EGITMEN] VALUES ('00000000004', 'Selin Aydın', 33)",

                        "INSERT INTO [GOSTERI] VALUES (101, 'Kuşları Tanıyalım', 80, #12/07/2026#, #10:30:00#)",
                        "INSERT INTO [GOSTERI] VALUES (102, 'Memelilerle Tanışma', 100, #12/07/2026#, #13:00:00#)",
                        "INSERT INTO [GOSTERI] VALUES (103, 'Hayvan Beslenmesi', 90, #12/08/2026#, #11:00:00#)",
                        "INSERT INTO [GOSTERI] VALUES (104, 'Hayvan Bakımı', 75, #12/08/2026#, #14:30:00#)",

                        "INSERT INTO [GOSTERI_ALANI] VALUES (1, 'Kuzey Alanı, A Bölümü', 120)",
                        "INSERT INTO [GOSTERI_ALANI] VALUES (2, 'Bahçe Alanı, B Bölümü', 80)",
                        "INSERT INTO [GOSTERI_ALANI] VALUES (3, 'Eğitim Alanı, C Bölümü', 60)",

                        "INSERT INTO [HAYVAN] VALUES ('H001', 'Mavi', 'Mavi-sarı ara', 'Dişi', 6, '00000000001')",
                        "INSERT INTO [HAYVAN] VALUES ('H002', 'Poyraz', 'Sultan papağanı', 'Erkek', 4, '00000000001')",
                        "INSERT INTO [HAYVAN] VALUES ('H003', 'Tarçın', 'Alpaka', 'Dişi', 5, '00000000002')",
                        "INSERT INTO [HAYVAN] VALUES ('H004', 'Çakıl', 'Shetland midillisi', 'Erkek', 8, '00000000003')",
                        "INSERT INTO [HAYVAN] VALUES ('H005', 'Zeytin', 'Hollanda lop tavşanı', 'Dişi', 3, '00000000004')",
                        "INSERT INTO [HAYVAN] VALUES ('H006', 'Fındık', 'Alpaka', 'Erkek', 4, '00000000002')",

                        "INSERT INTO [EGITMEN_TELEFON] VALUES ('00000000001', '00000000001')",
                        "INSERT INTO [EGITMEN_TELEFON] VALUES ('00000000001', '00000000002')",
                        "INSERT INTO [EGITMEN_TELEFON] VALUES ('00000000002', '00000000003')",
                        "INSERT INTO [EGITMEN_TELEFON] VALUES ('00000000003', '00000000004')",
                        "INSERT INTO [EGITMEN_TELEFON] VALUES ('00000000004', '00000000005')",

                        "INSERT INTO [HAYVAN_GOSTERI] VALUES ('H001', 101)",
                        "INSERT INTO [HAYVAN_GOSTERI] VALUES ('H002', 101)",
                        "INSERT INTO [HAYVAN_GOSTERI] VALUES ('H003', 102)",
                        "INSERT INTO [HAYVAN_GOSTERI] VALUES ('H004', 102)",
                        "INSERT INTO [HAYVAN_GOSTERI] VALUES ('H006', 102)",
                        "INSERT INTO [HAYVAN_GOSTERI] VALUES ('H001', 103)",
                        "INSERT INTO [HAYVAN_GOSTERI] VALUES ('H003', 103)",
                        "INSERT INTO [HAYVAN_GOSTERI] VALUES ('H005', 104)",
                        "INSERT INTO [HAYVAN_GOSTERI] VALUES ('H004', 104)",

                        "INSERT INTO [EGITMEN_GOSTERI] VALUES ('00000000001', 101)",
                        "INSERT INTO [EGITMEN_GOSTERI] VALUES ('00000000002', 102)",
                        "INSERT INTO [EGITMEN_GOSTERI] VALUES ('00000000003', 102)",
                        "INSERT INTO [EGITMEN_GOSTERI] VALUES ('00000000001', 103)",
                        "INSERT INTO [EGITMEN_GOSTERI] VALUES ('00000000002', 103)",
                        "INSERT INTO [EGITMEN_GOSTERI] VALUES ('00000000004', 104)",
                        "INSERT INTO [EGITMEN_GOSTERI] VALUES ('00000000003', 104)",

                        "INSERT INTO [GOSTERI_ALAN] VALUES (101, 1)",
                        "INSERT INTO [GOSTERI_ALAN] VALUES (102, 2)",
                        "INSERT INTO [GOSTERI_ALAN] VALUES (103, 1)",
                        "INSERT INTO [GOSTERI_ALAN] VALUES (103, 3)",
                        "INSERT INTO [GOSTERI_ALAN] VALUES (104, 3)"
                    };

                    foreach (string sql in komutlar)
                    {
                        using (OleDbCommand cmd = new OleDbCommand(sql, conn))
                        {
                            cmd.ExecuteNonQuery();
                        }
                    }
                }
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            using (FrmLogin login = new FrmLogin())
            {
                if (login.ShowDialog() == DialogResult.OK)
                {
                    Application.Run(new Form1());
                }
            }
        }
    }
}