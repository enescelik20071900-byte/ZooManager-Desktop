using System;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using System.Windows.Forms;
using ZooManagementApp.DataAccess;

namespace ZooManagementApp.UserControls
{
    public partial class UcGosteriler : UserControl
    {
        private NumericUpDown numGosteriNo;
        private TextBox txtGosteriAdi;
        private NumericUpDown numFiyat;
        private DateTimePicker dtpTarih;
        private DateTimePicker dtpSaat;
        private DataGridView dgvGosteriler;

        public UcGosteriler()
        {
            InitializeComponent();
            ArayuzuOlustur();
            GosterileriListele();
            PdfButonuEkle();
        }

        private void PdfButonuEkle()
        {
            Button btnPdfBilet = new Button
            {
                Text = "PDF Bilet Kes",
                BackColor = Color.FromArgb(139, 92, 246),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Size = new Size(125, 32),
                Cursor = Cursors.Hand
            };
            btnPdfBilet.FlatAppearance.BorderSize = 0;

            Button btnSatisRaporu = new Button
            {
                Text = "Satış Raporu",
                BackColor = Color.FromArgb(15, 23, 42),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Size = new Size(120, 32),
                Cursor = Cursors.Hand
            };
            btnSatisRaporu.FlatAppearance.BorderSize = 0;

            Control hedefPanel = this;
            Point konumPdf = new Point(this.Width - 335, 34);
            Point konumRapor = new Point(this.Width - 465, 34);
            AnchorStyles anchor = AnchorStyles.Top | AnchorStyles.Right;

            foreach (Control p in this.Controls)
            {
                foreach (Control c in p.Controls)
                {
                    if (c is Button b && b.Text.Contains("Excel"))
                    {
                        hedefPanel = p;
                        konumPdf = new Point(b.Left - 135, b.Top);
                        konumRapor = new Point(b.Left - 265, b.Top);
                        btnPdfBilet.Height = b.Height;
                        btnSatisRaporu.Height = b.Height;
                        anchor = b.Anchor;
                        break;
                    }
                }
            }

            btnPdfBilet.Location = konumPdf;
            btnPdfBilet.Anchor = anchor;

            btnSatisRaporu.Location = konumRapor;
            btnSatisRaporu.Anchor = anchor;

            btnPdfBilet.Click += (s, e) =>
            {
                if (dgvGosteriler == null || dgvGosteriler.CurrentRow == null)
                {
                    MessageBox.Show("Lütfen önce tablodan bir gösteri seçin!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var row = dgvGosteriler.CurrentRow;
                string kod = row.Cells[0].Value?.ToString() ?? "G01";
                string ad = row.Cells[1].Value?.ToString() ?? "Özel Gösteri";
                string fiyat = row.Cells[2].Value?.ToString() ?? "100";

                string tarih = DateTime.TryParse(row.Cells[3].Value?.ToString(), out DateTime dtTarih)
                    ? dtTarih.ToString("dd.MM.yyyy")
                    : (row.Cells[3].Value?.ToString() ?? DateTime.Today.ToString("dd.MM.yyyy"));

                string saat = DateTime.TryParse(row.Cells[4].Value?.ToString(), out DateTime dtSaat)
                    ? dtSaat.ToString("HH:mm")
                    : (row.Cells[4].Value?.ToString() ?? "14:00");

                DataAccess.PdfTicketPrinter.BiletPdfOlustur(
                    kod, ad, tarih, saat, fiyat,
                    DataAccess.SecurityHelper.AktifKullanici ?? "admin");
            };

            btnSatisRaporu.Click += (s, e) => SatisRaporuGoster();

            hedefPanel.Controls.Add(btnPdfBilet);
            hedefPanel.Controls.Add(btnSatisRaporu);
            btnPdfBilet.BringToFront();
            btnSatisRaporu.BringToFront();
        }

        private void SatisRaporuGoster()
        {
            DataTable dtLog;
            try
            {
                dtLog = DatabaseHelper.ExecuteQuery(
                    "SELECT BiletNo AS [Bilet No], GosteriNo AS [Gösteri Kodu], GosteriAdi AS [Gösteri Adı], " +
                    "Tutar AS [Tutar (₺)], KesenKullanici AS [Düzenleyen], KesimTarihi AS [Kesim Tarihi] " +
                    "FROM BILET_SATIS_LOG ORDER BY LogID DESC");
            }
            catch
            {
                MessageBox.Show("Henüz kesilmiş bir bilet kaydı bulunmuyor.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            decimal toplamCiro = 0;
            foreach (DataRow r in dtLog.Rows)
            {
                if (decimal.TryParse(r["Tutar (₺)"].ToString(), out decimal tutar))
                    toplamCiro += tutar;
            }

            Form frmRapor = new Form
            {
                Text = "Bilet Satış Geçmişi & Ciro Raporu (Audit Log)",
                Size = new Size(860, 480),
                StartPosition = FormStartPosition.CenterParent,
                BackColor = Color.FromArgb(241, 245, 249),
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false
            };

            Panel pnlOzet = new Panel
            {
                Dock = DockStyle.Top,
                Height = 65,
                BackColor = Color.FromArgb(15, 23, 42),
                Padding = new Padding(20, 0, 20, 0)
            };

            Label lblOzet = new Label
            {
                Text = $"Toplam Kesilen Bilet: {dtLog.Rows.Count} Adet    |    Toplam Bilet Cirosu: {toplamCiro:N2} ₺",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 11.5f, FontStyle.Bold),
                Dock = DockStyle.Left,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoSize = true
            };

            Button btnCsv = new Button
            {
                Text = "Raporu CSV Aktar",
                BackColor = Color.FromArgb(16, 185, 129),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Size = new Size(140, 32),
                Location = new Point(685, 16),
                Cursor = Cursors.Hand
            };
            btnCsv.FlatAppearance.BorderSize = 0;

            DataGridView dgvRapor = new DataGridView
            {
                Dock = DockStyle.Fill,
                DataSource = dtLog,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                RowHeadersVisible = false,
                AllowUserToAddRows = false,
                ReadOnly = true,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                EnableHeadersVisualStyles = false
            };
            dgvRapor.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 41, 59);
            dgvRapor.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvRapor.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            dgvRapor.ColumnHeadersHeight = 34;
            dgvRapor.DefaultCellStyle.Font = new Font("Segoe UI", 9.5f);
            dgvRapor.RowTemplate.Height = 28;

            btnCsv.Click += (s, e) => DataAccess.CsvExporter.DataGridViewToCsv(dgvRapor, "Bilet_Satis_Ciro_Raporu");

            pnlOzet.Controls.Add(lblOzet);
            pnlOzet.Controls.Add(btnCsv);
            frmRapor.Controls.Add(dgvRapor);
            frmRapor.Controls.Add(pnlOzet);
            frmRapor.ShowDialog();
        }

        private void ArayuzuOlustur()
        {
            this.BackColor = Color.FromArgb(241, 245, 249);
            this.Padding = new Padding(10);

            Panel solKart = new Panel
            {
                Dock = DockStyle.Left,
                Width = 340,
                BackColor = Color.White,
                Padding = new Padding(20)
            };

            Label lblBaslik = new Label
            {
                Text = "Gösteri Bilgileri",
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Dock = DockStyle.Top,
                Height = 35
            };

            Panel formPaneli = new Panel { Dock = DockStyle.Top, Height = 335 };

            Label lblNo = EtiketOlustur("Gösteri No:", 5);
            numGosteriNo = new NumericUpDown
            {
                Location = new Point(0, 27),
                Width = 295,
                Font = new Font("Segoe UI", 10F),
                Minimum = 100,
                Maximum = 9999,
                Value = 105
            };

            Label lblAd = EtiketOlustur("Gösteri Adı:", 68);
            txtGosteriAdi = new TextBox
            {
                Location = new Point(0, 90),
                Width = 295,
                Font = new Font("Segoe UI", 10F)
            };

            Label lblFiyat = EtiketOlustur("Bilet Fiyatı (TL):", 131);
            numFiyat = new NumericUpDown
            {
                Location = new Point(0, 153),
                Width = 295,
                Font = new Font("Segoe UI", 10F),
                Minimum = 0,
                Maximum = 10000,
                DecimalPlaces = 2,
                Value = 90
            };

            Label lblTarih = EtiketOlustur("Gösteri Tarihi:", 194);
            dtpTarih = new DateTimePicker
            {
                Location = new Point(0, 216),
                Width = 295,
                Font = new Font("Segoe UI", 10F),
                Format = DateTimePickerFormat.Short
            };

            Label lblSaat = EtiketOlustur("Gösteri Saati:", 257);
            dtpSaat = new DateTimePicker
            {
                Location = new Point(0, 279),
                Width = 295,
                Font = new Font("Segoe UI", 10F),
                Format = DateTimePickerFormat.Custom,
                CustomFormat = "HH:mm",
                ShowUpDown = true
            };

            formPaneli.Controls.AddRange(new Control[]
            {
                lblNo, numGosteriNo, lblAd, txtGosteriAdi,
                lblFiyat, numFiyat, lblTarih, dtpTarih, lblSaat, dtpSaat
            });

            Panel butonPaneli = new Panel { Dock = DockStyle.Top, Height = 110 };
            Button btnEkle = IslemButonu("Ekle", Color.FromArgb(16, 185, 129), new Point(0, 10), new Size(142, 40));
            Button btnGuncelle = IslemButonu("Güncelle", Color.FromArgb(59, 130, 246), new Point(153, 10), new Size(142, 40));
            Button btnSil = IslemButonu("Sil", Color.FromArgb(239, 68, 68), new Point(0, 60), new Size(142, 40));
            Button btnTemizle = IslemButonu("Temizle", Color.FromArgb(100, 116, 139), new Point(153, 60), new Size(142, 40));

            btnEkle.Click += BtnEkle_Click;
            btnGuncelle.Click += BtnGuncelle_Click;
            btnSil.Click += BtnSil_Click;
            btnTemizle.Click += (s, e) => FormuTemizle();

            butonPaneli.Controls.AddRange(new Control[] { btnEkle, btnGuncelle, btnSil, btnTemizle });

            solKart.Controls.Add(butonPaneli);
            solKart.Controls.Add(formPaneli);
            solKart.Controls.Add(lblBaslik);

            // SAĞ PANEL
            Panel sagKart = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Padding = new Padding(20)
            };

            Panel ustBar = new Panel { Dock = DockStyle.Top, Height = 40 };

            Label lblListe = new Label
            {
                Text = "Planlı Gösteriler",
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Dock = DockStyle.Left,
                Width = 250,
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
            btnExcel.Click += (s, e) => CsvExporter.DataGridViewToCsv(dgvGosteriler, "Gosteri_Listesi");

            ustBar.Controls.Add(lblListe);
            ustBar.Controls.Add(btnExcel);

            Panel tabloBosluk = new Panel { Dock = DockStyle.Top, Height = 10 };

            dgvGosteriler = new DataGridView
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

            dgvGosteriler.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 41, 59);
            dgvGosteriler.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvGosteriler.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
            dgvGosteriler.ColumnHeadersHeight = 38;
            dgvGosteriler.DefaultCellStyle.Font = new Font("Segoe UI", 10F);
            dgvGosteriler.DefaultCellStyle.ForeColor = Color.FromArgb(51, 65, 85);
            dgvGosteriler.DefaultCellStyle.SelectionBackColor = Color.FromArgb(209, 250, 229);
            dgvGosteriler.DefaultCellStyle.SelectionForeColor = Color.FromArgb(6, 78, 59);
            dgvGosteriler.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
            dgvGosteriler.RowTemplate.Height = 34;
            dgvGosteriler.CellClick += DgvGosteriler_CellClick;

            sagKart.Controls.Add(dgvGosteriler);
            sagKart.Controls.Add(tabloBosluk);
            sagKart.Controls.Add(ustBar);

            Panel bosluk = new Panel { Dock = DockStyle.Left, Width = 18 };
            this.Controls.Add(sagKart);
            this.Controls.Add(bosluk);
            this.Controls.Add(solKart);
        }

        private Label EtiketOlustur(string metin, int y)
        {
            return new Label
            {
                Text = metin,
                Location = new Point(0, y),
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(71, 85, 105)
            };
        }

        private Button IslemButonu(string metin, Color renk, Point konum, Size boyut)
        {
            Button btn = new Button
            {
                Text = metin,
                BackColor = renk,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                Location = konum,
                Size = boyut,
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            return btn;
        }

        private void GosterileriListele()
        {
            try
            {
                dgvGosteriler.DataSource = DatabaseHelper.ExecuteQuery("SELECT * FROM GOSTERI ORDER BY GosteriNo ASC");
                if (dgvGosteriler.Columns.Contains("Saat"))
                    dgvGosteriler.Columns["Saat"].DefaultCellStyle.Format = "HH:mm";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Gösteriler yüklenemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DgvGosteriler_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            DataGridViewRow row = dgvGosteriler.Rows[e.RowIndex];

            numGosteriNo.Value = Convert.ToDecimal(row.Cells[0].Value);
            numGosteriNo.Enabled = false;
            txtGosteriAdi.Text = row.Cells[1].Value?.ToString();
            numFiyat.Value = Convert.ToDecimal(row.Cells[2].Value);

            if (row.Cells.Count > 3 && DateTime.TryParse(row.Cells[3].Value?.ToString(), out DateTime tarih))
                dtpTarih.Value = tarih;

            if (row.Cells.Count > 4 && DateTime.TryParse(row.Cells[4].Value?.ToString(), out DateTime saat))
                dtpSaat.Value = DateTime.Today.Add(saat.TimeOfDay);
        }

        private void BtnEkle_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtGosteriAdi.Text))
            {
                MessageBox.Show("Lütfen Gösteri Adı girin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                DataTable sema = DatabaseHelper.ExecuteQuery("SELECT TOP 1 * FROM GOSTERI");
                DateTime accessSaat = new DateTime(1899, 12, 30, dtpSaat.Value.Hour, dtpSaat.Value.Minute, 0);

                if (sema.Columns.Count >= 5)
                {
                    DatabaseHelper.ExecuteNonQuery(
                        $"INSERT INTO GOSTERI ([{sema.Columns[0].ColumnName}], [{sema.Columns[1].ColumnName}], [{sema.Columns[2].ColumnName}], [{sema.Columns[3].ColumnName}], [{sema.Columns[4].ColumnName}]) VALUES (?, ?, ?, ?, ?)",
                        new OleDbParameter("@p1", (int)numGosteriNo.Value),
                        new OleDbParameter("@p2", txtGosteriAdi.Text.Trim()),
                        new OleDbParameter("@p3", numFiyat.Value),
                        new OleDbParameter("@p4", dtpTarih.Value.Date),
                        new OleDbParameter("@p5", accessSaat));
                }
                else
                {
                    DatabaseHelper.ExecuteNonQuery(
                        $"INSERT INTO GOSTERI ([{sema.Columns[0].ColumnName}], [{sema.Columns[1].ColumnName}], [{sema.Columns[2].ColumnName}], [{sema.Columns[3].ColumnName}]) VALUES (?, ?, ?, ?)",
                        new OleDbParameter("@p1", (int)numGosteriNo.Value),
                        new OleDbParameter("@p2", txtGosteriAdi.Text.Trim()),
                        new OleDbParameter("@p3", numFiyat.Value),
                        new OleDbParameter("@p4", dtpTarih.Value.Date));
                }

                MessageBox.Show("Gösteri eklendi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                GosterileriListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ekleme hatası: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnGuncelle_Click(object sender, EventArgs e)
        {
            if (numGosteriNo.Enabled)
            {
                MessageBox.Show("Lütfen tablodan güncellenecek gösteriyi seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                DataTable sema = DatabaseHelper.ExecuteQuery("SELECT TOP 1 * FROM GOSTERI");
                DateTime accessSaat = new DateTime(1899, 12, 30, dtpSaat.Value.Hour, dtpSaat.Value.Minute, 0);

                if (sema.Columns.Count >= 5)
                {
                    DatabaseHelper.ExecuteNonQuery(
                        $"UPDATE GOSTERI SET [{sema.Columns[1].ColumnName}] = ?, [{sema.Columns[2].ColumnName}] = ?, [{sema.Columns[3].ColumnName}] = ?, [{sema.Columns[4].ColumnName}] = ? WHERE [{sema.Columns[0].ColumnName}] = ?",
                        new OleDbParameter("@p1", txtGosteriAdi.Text.Trim()),
                        new OleDbParameter("@p2", numFiyat.Value),
                        new OleDbParameter("@p3", dtpTarih.Value.Date),
                        new OleDbParameter("@p4", accessSaat),
                        new OleDbParameter("@p5", (int)numGosteriNo.Value));
                }
                else
                {
                    DatabaseHelper.ExecuteNonQuery(
                        $"UPDATE GOSTERI SET [{sema.Columns[1].ColumnName}] = ?, [{sema.Columns[2].ColumnName}] = ?, [{sema.Columns[3].ColumnName}] = ? WHERE [{sema.Columns[0].ColumnName}] = ?",
                        new OleDbParameter("@p1", txtGosteriAdi.Text.Trim()),
                        new OleDbParameter("@p2", numFiyat.Value),
                        new OleDbParameter("@p3", dtpTarih.Value.Date),
                        new OleDbParameter("@p4", (int)numGosteriNo.Value));
                }

                MessageBox.Show("Gösteri güncellendi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                GosterileriListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Güncelleme hatası: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnSil_Click(object sender, EventArgs e)
        {
            if (numGosteriNo.Enabled)
            {
                MessageBox.Show("Lütfen tablodan silinecek gösteriyi seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (MessageBox.Show("Seçili gösteriyi silmek istediğinize emin misiniz?",
                "Onay", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;

            try
            {
                DataTable sema = DatabaseHelper.ExecuteQuery("SELECT TOP 1 * FROM GOSTERI");
                DatabaseHelper.ExecuteNonQuery($"DELETE FROM GOSTERI WHERE [{sema.Columns[0].ColumnName}] = ?",
                    new OleDbParameter("@p1", (int)numGosteriNo.Value));

                MessageBox.Show("Gösteri silindi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                GosterileriListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Bu gösteriye bağlı hayvan, eğitmen veya alan kaydı olduğu için silinemez:\n" + ex.Message,
                    "Referans Bütünlüğü Uyarısı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void FormuTemizle()
        {
            numGosteriNo.Enabled = true;
            numGosteriNo.Value = 105;
            txtGosteriAdi.Clear();
            numFiyat.Value = 90;
            dtpTarih.Value = DateTime.Today;
            dtpSaat.Value = DateTime.Today.AddHours(10);
        }
    }
}