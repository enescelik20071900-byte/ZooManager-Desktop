using System;
using System.Data;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using ZooManagementApp.DataAccess;

namespace ZooManagementApp.UserControls
{
    public partial class UcDashboard : UserControl
    {
        private Label lblHayvanSayisi, lblEgitmenSayisi, lblGosteriSayisi, lblAlanSayisi;
        private DataGridView dgvOzet;
        private Panel pnlCinsiyetChart, pnlEgitmenChart;
        private DataTable dtCinsiyet, dtEgitmenYuk;

        public UcDashboard()
        {
            InitializeComponent();
            TasarimiOlustur();
            VerileriYukle();
        }

        private void TasarimiOlustur()
        {
            this.BackColor = Color.FromArgb(241, 245, 249);
            this.Dock = DockStyle.Fill;
            this.Padding = new Padding(25);
            this.AutoScroll = true;

            // 1. Üst İstatistik Kartları (4 Adet)
            FlowLayoutPanel flpKartlar = new FlowLayoutPanel
            {
                Location = new Point(25, 20),
                Size = new Size(1050, 110),
                WrapContents = false,
                BackColor = Color.Transparent
            };

            flpKartlar.Controls.Add(KartOlustur("TOPLAM HAYVAN", Color.FromArgb(16, 185, 129), out lblHayvanSayisi));
            flpKartlar.Controls.Add(KartOlustur("AKTİF EĞİTMEN", Color.FromArgb(59, 130, 246), out lblEgitmenSayisi));
            flpKartlar.Controls.Add(KartOlustur("PLANLI GÖSTERİ", Color.FromArgb(245, 158, 11), out lblGosteriSayisi));
            flpKartlar.Controls.Add(KartOlustur("GÖSTERİ ALANI", Color.FromArgb(139, 92, 246), out lblAlanSayisi));
            this.Controls.Add(flpKartlar);

            // 2. Orta Alan: Canlı GDI+ Grafikler
            pnlCinsiyetChart = new Panel
            {
                Location = new Point(25, 145),
                Size = new Size(510, 230),
                BackColor = Color.White
            };
            pnlCinsiyetChart.Paint += PnlCinsiyetChart_Paint;
            this.Controls.Add(pnlCinsiyetChart);

            pnlEgitmenChart = new Panel
            {
                Location = new Point(550, 145),
                Size = new Size(510, 230),
                BackColor = Color.White
            };
            pnlEgitmenChart.Paint += PnlEgitmenChart_Paint;
            this.Controls.Add(pnlEgitmenChart);

            // 3. Alt Alan: Canlı Özet Tablosu ve Excel Butonu
            Panel pnlAlt = new Panel
            {
                Location = new Point(25, 390),
                Size = new Size(1035, 300),
                BackColor = Color.White,
                Padding = new Padding(15)
            };

            Label lblTabloBaslik = new Label
            {
                Text = "Hayvanlar ve Sorumlu Eğitmenleri (Canlı Özet)",
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Location = new Point(15, 15),
                AutoSize = true
            };
            pnlAlt.Controls.Add(lblTabloBaslik);

            Button btnExcel = new Button
            {
                Text = "Excel (CSV) Aktar",
                BackColor = Color.FromArgb(16, 185, 129),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9, FontStyle.Bold),
                Size = new Size(140, 32),
                Location = new Point(880, 10),
                Cursor = Cursors.Hand
            };
            btnExcel.FlatAppearance.BorderSize = 0;
            btnExcel.Click += (s, e) => CsvExporter.DataGridViewToCsv(dgvOzet, "Hayvan_Egitmen_Ozet");
            pnlAlt.Controls.Add(btnExcel);

            dgvOzet = new DataGridView
            {
                Location = new Point(15, 52),
                Size = new Size(1005, 230),
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                RowHeadersVisible = false,
                AllowUserToAddRows = false,
                ReadOnly = true,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                EnableHeadersVisualStyles = false
            };
            dgvOzet.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(15, 23, 42);
            dgvOzet.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvOzet.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            dgvOzet.ColumnHeadersHeight = 34;
            dgvOzet.DefaultCellStyle.Font = new Font("Segoe UI", 9.5f);
            dgvOzet.RowTemplate.Height = 28;
            pnlAlt.Controls.Add(dgvOzet);

            this.Controls.Add(pnlAlt);
        }

        private Panel KartOlustur(string baslik, Color seritRengi, out Label lblDeger)
        {
            Panel kart = new Panel
            {
                Size = new Size(248, 95),
                BackColor = Color.White,
                Margin = new Padding(0, 0, 15, 0)
            };

            Panel ustSerit = new Panel
            {
                Dock = DockStyle.Top,
                Height = 4,
                BackColor = seritRengi
            };
            kart.Controls.Add(ustSerit);

            Label lblBaslik = new Label
            {
                Text = baslik,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(100, 116, 139),
                Location = new Point(16, 16),
                AutoSize = true
            };
            kart.Controls.Add(lblBaslik);

            lblDeger = new Label
            {
                Text = "0",
                Font = new Font("Segoe UI", 22, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Location = new Point(14, 42),
                AutoSize = true
            };
            kart.Controls.Add(lblDeger);

            return kart;
        }

        public void VerileriYukle()
        {
            try
            {
                lblHayvanSayisi.Text = DatabaseHelper.ExecuteScalar("SELECT COUNT(*) FROM HAYVAN")?.ToString() ?? "0";
                lblEgitmenSayisi.Text = DatabaseHelper.ExecuteScalar("SELECT COUNT(*) FROM EGITMEN")?.ToString() ?? "0";
                lblGosteriSayisi.Text = DatabaseHelper.ExecuteScalar("SELECT COUNT(*) FROM GOSTERI")?.ToString() ?? "0";
                lblAlanSayisi.Text = DatabaseHelper.ExecuteScalar("SELECT COUNT(*) FROM GOSTERI_ALANI")?.ToString() ?? "0";

                // Grafik 1 Verisi: Cinsiyet Dağılımı
                dtCinsiyet = DatabaseHelper.ExecuteQuery("SELECT Cinsiyet, COUNT(*) AS Sayi FROM HAYVAN GROUP BY Cinsiyet");

                // Grafik 2 Verisi: Eğitmen Başına Hayvan Sayısı
                dtEgitmenYuk = DatabaseHelper.ExecuteQuery(
      "SELECT E.Ad, COUNT(H.HayvanKod) AS HayvanSayisi " +
      "FROM EGITMEN E LEFT JOIN HAYVAN H ON E.KimlikNo = H.KimlikNo " +
      "GROUP BY E.Ad");

                // Alt Tablo Verisi
                string ozetQuery = @"SELECT H.HayvanKod AS [Kod], H.Ad AS [Hayvan Adı], H.Irk AS [Irk], 
                            H.Cinsiyet, H.Yas AS [Yaş], E.Ad AS [Sorumlu Eğitmen]
                     FROM HAYVAN H 
                     INNER JOIN EGITMEN E ON H.KimlikNo = E.KimlikNo
                     ORDER BY H.HayvanKod";
                dgvOzet.DataSource = DatabaseHelper.ExecuteQuery(ozetQuery);

                pnlCinsiyetChart.Invalidate();
                pnlEgitmenChart.Invalidate();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Dashboard yüklenirken hata: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // SOL GRAFİK: Cinsiyet Dağılımı (Donut Chart)
        private void PnlCinsiyetChart_Paint(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            g.DrawString("Hayvan Cinsiyet Dağılımı", new Font("Segoe UI", 10.5f, FontStyle.Bold),
                new SolidBrush(Color.FromArgb(30, 41, 59)), 16, 14);

            if (dtCinsiyet == null || dtCinsiyet.Rows.Count == 0) return;

            int toplam = 0;
            foreach (DataRow row in dtCinsiyet.Rows)
                toplam += Convert.ToInt32(row["Sayi"]);

            if (toplam == 0) return;

            Color[] renkler = { Color.FromArgb(16, 185, 129), Color.FromArgb(59, 130, 246), Color.FromArgb(245, 158, 11) };
            Rectangle rect = new Rectangle(35, 52, 145, 145);
            float baslangicAci = -90f;

            for (int i = 0; i < dtCinsiyet.Rows.Count; i++)
            {
                string etiket = dtCinsiyet.Rows[i]["Cinsiyet"].ToString();
                int sayi = Convert.ToInt32(dtCinsiyet.Rows[i]["Sayi"]);
                float taramaAci = (sayi / (float)toplam) * 360f;
                Color c = renkler[i % renkler.Length];

                using (SolidBrush br = new SolidBrush(c))
                    g.FillPie(br, rect, baslangicAci, taramaAci);

                // Sağ tarafa Legend (Açıklama) çiz
                int ly = 70 + (i * 34);
                using (SolidBrush br = new SolidBrush(c))
                    g.FillEllipse(br, 215, ly + 3, 12, 12);

                double yuzde = Math.Round((sayi / (double)toplam) * 100, 1);
                g.DrawString($"{etiket}: {sayi} (%{yuzde})", new Font("Segoe UI", 9.5f, FontStyle.Bold),
                    new SolidBrush(Color.FromArgb(51, 65, 85)), 235, ly);

                baslangicAci += taramaAci;
            }

            // Ortadaki beyaz boşluk (Donut efekti)
            g.FillEllipse(Brushes.White, 68, 85, 79, 79);
            StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
            g.DrawString($"Toplam\n{toplam}", new Font("Segoe UI", 9.5f, FontStyle.Bold),
                new SolidBrush(Color.FromArgb(15, 23, 42)), new RectangleF(68, 85, 79, 79), sf);
        }

        // SAĞ GRAFİK: Eğitmen İş Yükü (Yatay Bar Chart)
        private void PnlEgitmenChart_Paint(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            g.DrawString("Eğitmen Başına Sorumlu Hayvan Sayısı", new Font("Segoe UI", 10.5f, FontStyle.Bold),
                new SolidBrush(Color.FromArgb(30, 41, 59)), 16, 14);

            if (dtEgitmenYuk == null || dtEgitmenYuk.Rows.Count == 0) return;

            int maxDeger = 1;
            foreach (DataRow row in dtEgitmenYuk.Rows)
            {
                int val = Convert.ToInt32(row["HayvanSayisi"]);
                if (val > maxDeger) maxDeger = val;
            }

            int y = 55;
            int maxBarGenislik = 280;
            Font fontAd = new Font("Segoe UI", 9f, FontStyle.Bold);
            Font fontSayi = new Font("Segoe UI", 9f, FontStyle.Bold);

            foreach (DataRow row in dtEgitmenYuk.Rows)
            {
                string ad = row["Ad"].ToString();
                int sayi = Convert.ToInt32(row["HayvanSayisi"]);
                int barGenislik = sayi == 0 ? 6 : (int)((sayi / (float)maxDeger) * maxBarGenislik);

                g.DrawString(ad, fontAd, new SolidBrush(Color.FromArgb(51, 65, 85)), 18, y + 2);

                // Arka plan gri iz
                g.FillRectangle(new SolidBrush(Color.FromArgb(241, 245, 249)), 145, y, maxBarGenislik, 20);
                // Değer çubuğu
                g.FillRectangle(new SolidBrush(Color.FromArgb(59, 130, 246)), 145, y, barGenislik, 20);

                g.DrawString(sayi.ToString(), fontSayi, new SolidBrush(Color.FromArgb(15, 23, 42)), 145 + barGenislik + 8, y + 2);

                y += 36;
                if (y > 200) break;
            }
        }
    }
}