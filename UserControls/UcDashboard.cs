using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using ZooManagementApp.DataAccess;

namespace ZooManagementApp.UserControls
{
    public partial class UcDashboard : UserControl
    {
        private Label lblHayvanSayisi;
        private Label lblEgitmenSayisi;
        private Label lblGosteriSayisi;
        private Label lblAlanSayisi;
        private DataGridView dgvOzet;

        public UcDashboard()
        {
            InitializeComponent();
            ArayuzuOlustur();
            VerileriYukle();
        }

        private void ArayuzuOlustur()
        {
            this.BackColor = Color.FromArgb(241, 245, 249);
            this.Padding = new Padding(10);

            // Üst 4 İstatistik Kartı
            TableLayoutPanel kartPaneli = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 135,
                ColumnCount = 4,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 20)
            };
            for (int i = 0; i < 4; i++)
                kartPaneli.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));

            kartPaneli.Controls.Add(KartOlustur("TOPLAM HAYVAN", Color.FromArgb(16, 185, 129), out lblHayvanSayisi), 0, 0);
            kartPaneli.Controls.Add(KartOlustur("AKTİF EĞİTMEN", Color.FromArgb(59, 130, 246), out lblEgitmenSayisi), 1, 0);
            kartPaneli.Controls.Add(KartOlustur("PLANLI GÖSTERİ", Color.FromArgb(245, 158, 11), out lblGosteriSayisi), 2, 0);
            kartPaneli.Controls.Add(KartOlustur("GÖSTERİ ALANI", Color.FromArgb(139, 92, 246), out lblAlanSayisi), 3, 0);

            // Alt Kısım: Özet Tablo Kartı
            Panel tabloKarti = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Padding = new Padding(20)
            };

            Panel tabloUstBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 40
            };

            Label lblTabloBaslik = new Label
            {
                Text = "Hayvanlar ve Sorumlu Eğitmenleri (Canlı Özet)",
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Dock = DockStyle.Left,
                Width = 450,
                TextAlign = ContentAlignment.MiddleLeft
            };

            Button btnExcel = new Button
            {
                Text = "Excel (CSV) Aktar",
                Dock = DockStyle.Right,
                Width = 155,
                BackColor = Color.FromArgb(16, 185, 129),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnExcel.FlatAppearance.BorderSize = 0;
            btnExcel.Click += (s, e) => CsvExporter.DataGridViewToCsv(dgvOzet, "Hayvan_Egitmen_Ozet");

            tabloUstBar.Controls.Add(lblTabloBaslik);
            tabloUstBar.Controls.Add(btnExcel);

            Panel tabloBosluk = new Panel { Dock = DockStyle.Top, Height = 10 };

            dgvOzet = new DataGridView
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                EnableHeadersVisualStyles = false
            };

            dgvOzet.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 41, 59);
            dgvOzet.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvOzet.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
            dgvOzet.ColumnHeadersHeight = 38;

            dgvOzet.DefaultCellStyle.Font = new Font("Segoe UI", 10F);
            dgvOzet.DefaultCellStyle.ForeColor = Color.FromArgb(51, 65, 85);
            dgvOzet.DefaultCellStyle.SelectionBackColor = Color.FromArgb(209, 250, 229);
            dgvOzet.DefaultCellStyle.SelectionForeColor = Color.FromArgb(6, 78, 59);
            dgvOzet.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
            dgvOzet.RowTemplate.Height = 34;

            tabloKarti.Controls.Add(dgvOzet);
            tabloKarti.Controls.Add(tabloBosluk);
            tabloKarti.Controls.Add(tabloUstBar);

            Panel bosluk = new Panel { Dock = DockStyle.Top, Height = 20 };

            this.Controls.Add(tabloKarti);
            this.Controls.Add(bosluk);
            this.Controls.Add(kartPaneli);
        }

        private Panel KartOlustur(string baslik, Color seritRengi, out Label degerLabel)
        {
            Panel kart = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(6),
                Padding = new Padding(16)
            };

            Panel ustSerit = new Panel
            {
                Dock = DockStyle.Top,
                Height = 5,
                BackColor = seritRengi
            };

            Label lblBaslik = new Label
            {
                Text = baslik,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(100, 116, 139),
                Dock = DockStyle.Top,
                Height = 28,
                TextAlign = ContentAlignment.BottomLeft
            };

            degerLabel = new Label
            {
                Text = "0",
                Font = new Font("Segoe UI", 24F, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft
            };

            kart.Controls.Add(degerLabel);
            kart.Controls.Add(lblBaslik);
            kart.Controls.Add(ustSerit);
            return kart;
        }

        private void VerileriYukle()
        {
            try
            {
                lblHayvanSayisi.Text = DatabaseHelper.ExecuteScalar("SELECT COUNT(*) FROM HAYVAN").ToString();
                lblEgitmenSayisi.Text = DatabaseHelper.ExecuteScalar("SELECT COUNT(*) FROM EGITMEN").ToString();
                lblGosteriSayisi.Text = DatabaseHelper.ExecuteScalar("SELECT COUNT(*) FROM GOSTERI").ToString();
                lblAlanSayisi.Text = DatabaseHelper.ExecuteScalar("SELECT COUNT(*) FROM GOSTERI_ALANI").ToString();

                string sql = @"SELECT H.HayvanKod AS [Kod], H.Ad AS [Hayvan Adı], H.Irk AS [Irk], 
                                      H.Cinsiyet AS [Cinsiyet], H.Yas AS [Yaş], E.Ad AS [Sorumlu Eğitmen]
                               FROM HAYVAN H 
                               INNER JOIN EGITMEN E ON H.KimlikNo = E.KimlikNo 
                               ORDER BY H.HayvanKod ASC";
                dgvOzet.DataSource = DatabaseHelper.ExecuteQuery(sql);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Dashboard verileri yüklenirken hata oluştu: " + ex.Message,
                    "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}