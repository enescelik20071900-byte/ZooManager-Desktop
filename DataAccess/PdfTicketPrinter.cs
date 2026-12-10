using System;
using System.Data.OleDb;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using System.Windows.Forms;

namespace ZooManagementApp.DataAccess
{
    public static class PdfTicketPrinter
    {
        public static void BiletPdfOlustur(string gosteriKod, string gosteriAdi, string tarih, string saat, string fiyat, string kesenKullanici)
        {
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Filter = "PDF Dosyası (*.pdf)|*.pdf";
                sfd.FileName = $"Bilet_{gosteriKod}_{DateTime.Now:yyyyMMdd_HHmm}.pdf";
                sfd.Title = "Gösteri Biletini PDF Olarak Kaydet";

                if (sfd.ShowDialog() != DialogResult.OK)
                    return;

                string biletNo = $"ZM-{gosteriKod}-{DateTime.Now:HHmmss}";

                PrintDocument pd = new PrintDocument();
                pd.PrinterSettings.PrinterName = "Microsoft Print to PDF";
                pd.PrinterSettings.PrintToFile = true;
                pd.PrinterSettings.PrintFileName = sfd.FileName;

                pd.PrintPage += (sender, e) =>
                {
                    Graphics g = e.Graphics;
                    g.SmoothingMode = SmoothingMode.AntiAlias;

                    // Dış Bilet Çerçevesi
                    Rectangle kart = new Rectangle(60, 60, 680, 340);
                    g.FillRectangle(new SolidBrush(Color.FromArgb(248, 250, 252)), kart);
                    g.DrawRectangle(new Pen(Color.FromArgb(15, 23, 42), 2), kart);

                    // Üst Koyu Kurumsal Başlık Bandı
                    Rectangle ustBant = new Rectangle(60, 60, 680, 75);
                    g.FillRectangle(new SolidBrush(Color.FromArgb(15, 23, 42)), ustBant);

                    g.DrawString("ZOO MANAGER", new Font("Segoe UI", 18, FontStyle.Bold), Brushes.White, 85, 74);
                    g.DrawString("RESMİ ZİYARETÇİ GÖSTERİ BİLETİ", new Font("Segoe UI", 9.5f, FontStyle.Bold),
                        new SolidBrush(Color.FromArgb(16, 185, 129)), 87, 106);

                    g.DrawString($"BİLET NO: {biletNo}", new Font("Consolas", 10.5f, FontStyle.Bold),
                        Brushes.White, 510, 90);

                    // Sol Bilgi Alanı
                    Font lblFont = new Font("Segoe UI", 9f, FontStyle.Bold);
                    Font valFont = new Font("Segoe UI", 13f, FontStyle.Bold);
                    Brush griBrush = new SolidBrush(Color.FromArgb(100, 116, 139));
                    Brush koyuBrush = new SolidBrush(Color.FromArgb(15, 23, 42));

                    g.DrawString("GÖSTERİ ADI", lblFont, griBrush, 85, 155);
                    g.DrawString(gosteriAdi, valFont, koyuBrush, 85, 173);

                    g.DrawString("TARİH & SAAT", lblFont, griBrush, 85, 218);
                    g.DrawString($"{tarih}  •  {saat}", new Font("Segoe UI", 11.5f, FontStyle.Bold), koyuBrush, 85, 236);

                    g.DrawString("BİLET ÜCRETİ", lblFont, griBrush, 85, 280);
                    g.DrawString($"{fiyat} ₺", new Font("Segoe UI", 14f, FontStyle.Bold),
                        new SolidBrush(Color.FromArgb(16, 185, 129)), 85, 298);

                    // Sağ Koçan Ayrımı (Kesik Çizgi)
                    Pen kesikKalem = new Pen(Color.FromArgb(148, 163, 184), 2) { DashStyle = DashStyle.Dash };
                    g.DrawLine(kesikKalem, 530, 135, 530, 400);

                    // Sağ Tarafta Simüle QR / Doğrulama Kodu
                    int qrX = 565, qrY = 160;
                    Random rnd = new Random(biletNo.GetHashCode());
                    for (int r = 0; r < 12; r++)
                    {
                        for (int c = 0; c < 12; c++)
                        {
                            if (rnd.Next(0, 2) == 1)
                                g.FillRectangle(koyuBrush, qrX + c * 11, qrY + r * 11, 10, 10);
                        }
                    }
                    g.DrawRectangle(new Pen(koyuBrush, 2), qrX - 4, qrY - 4, 139, 139);
                    g.DrawString("GİRİŞTE OKUTUNUZ", new Font("Segoe UI", 8f, FontStyle.Bold), griBrush, 575, 312);

                    // Alt Bilgi Satırı
                    g.DrawString($"Düzenleyen: {kesenKullanici}  |  Oluşturma: {DateTime.Now:dd.MM.yyyy HH:mm}  |  Tek Kişilik Geçerlidir",
                        new Font("Segoe UI", 8f), griBrush, 85, 372);
                };

                pd.Print();
                BiletLogKaydet(biletNo, gosteriKod, gosteriAdi, fiyat, kesenKullanici);

                if (MessageBox.Show("PDF gösteri bileti başarıyla oluşturuldu! Şimdi açmak ister misiniz?",
                    "Bilet Hazır", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = sfd.FileName,
                        UseShellExecute = true
                    });
                }
            }
        }

        private static void BiletLogKaydet(string biletNo, string gosteriNo, string gosteriAdi, string tutar, string kesenKullanici)
        {
            try
            {
                try
                {
                    DatabaseHelper.ExecuteScalar("SELECT COUNT(*) FROM BILET_SATIS_LOG");
                }
                catch
                {
                    string createSql = @"CREATE TABLE BILET_SATIS_LOG (
                                            LogID AUTOINCREMENT PRIMARY KEY,
                                            BiletNo TEXT(50),
                                            GosteriNo TEXT(20),
                                            GosteriAdi TEXT(100),
                                            Tutar TEXT(20),
                                            KesenKullanici TEXT(50),
                                            KesimTarihi TEXT(30)
                                         )";
                    DatabaseHelper.ExecuteNonQuery(createSql);
                }

                DatabaseHelper.ExecuteNonQuery(
                    "INSERT INTO BILET_SATIS_LOG (BiletNo, GosteriNo, GosteriAdi, Tutar, KesenKullanici, KesimTarihi) VALUES (?, ?, ?, ?, ?, ?)",
                    new OleDbParameter("@p1", biletNo),
                    new OleDbParameter("@p2", gosteriNo),
                    new OleDbParameter("@p3", gosteriAdi),
                    new OleDbParameter("@p4", tutar),
                    new OleDbParameter("@p5", kesenKullanici),
                    new OleDbParameter("@p6", DateTime.Now.ToString("dd.MM.yyyy HH:mm:ss")));
            }
            catch
            {
            }
        }
    }
}