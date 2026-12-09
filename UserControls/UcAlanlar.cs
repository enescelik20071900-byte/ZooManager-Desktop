using System;
using System.Data.OleDb;
using System.Drawing;
using System.Windows.Forms;
using ZooManagementApp.DataAccess;

namespace ZooManagementApp.UserControls
{
    public partial class UcAlanlar : UserControl
    {
        private NumericUpDown numAlanNo;
        private TextBox txtAlanAdi;
        private NumericUpDown numKapasite;
        private DataGridView dgvAlanlar;

        public UcAlanlar()
        {
            InitializeComponent();
            ArayuzuOlustur();
            AlanlariListele();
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
                Text = "Gösteri Alanı Bilgileri",
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Dock = DockStyle.Top,
                Height = 35
            };

            Panel formPaneli = new Panel { Dock = DockStyle.Top, Height = 210 };

            Label lblNo = EtiketOlustur("Alan Numarası (AlanNo):", 5);
            numAlanNo = new NumericUpDown
            {
                Location = new Point(0, 27),
                Width = 295,
                Font = new Font("Segoe UI", 10F),
                Minimum = 1,
                Maximum = 999,
                Value = 4
            };

            Label lblAd = EtiketOlustur("Alan Adı:", 68);
            txtAlanAdi = new TextBox
            {
                Location = new Point(0, 90),
                Width = 295,
                Font = new Font("Segoe UI", 10F)
            };

            Label lblKap = EtiketOlustur("Oturma Kapasitesi:", 131);
            numKapasite = new NumericUpDown
            {
                Location = new Point(0, 153),
                Width = 295,
                Font = new Font("Segoe UI", 10F),
                Minimum = 10,
                Maximum = 5000,
                Increment = 10,
                Value = 100
            };

            formPaneli.Controls.AddRange(new Control[] { lblNo, numAlanNo, lblAd, txtAlanAdi, lblKap, numKapasite });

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
                Text = "Kayıtlı Gösteri Alanları",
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
            btnExcel.Click += (s, e) => CsvExporter.DataGridViewToCsv(dgvAlanlar, "Gosteri_Alanlari_Listesi");

            ustBar.Controls.Add(lblListe);
            ustBar.Controls.Add(btnExcel);

            Panel tabloBosluk = new Panel { Dock = DockStyle.Top, Height = 10 };

            dgvAlanlar = new DataGridView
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

            dgvAlanlar.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 41, 59);
            dgvAlanlar.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvAlanlar.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
            dgvAlanlar.ColumnHeadersHeight = 38;
            dgvAlanlar.DefaultCellStyle.Font = new Font("Segoe UI", 10F);
            dgvAlanlar.DefaultCellStyle.ForeColor = Color.FromArgb(51, 65, 85);
            dgvAlanlar.DefaultCellStyle.SelectionBackColor = Color.FromArgb(209, 250, 229);
            dgvAlanlar.DefaultCellStyle.SelectionForeColor = Color.FromArgb(6, 78, 59);
            dgvAlanlar.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
            dgvAlanlar.RowTemplate.Height = 34;
            dgvAlanlar.CellClick += DgvAlanlar_CellClick;

            sagKart.Controls.Add(dgvAlanlar);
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

        private void AlanlariListele()
        {
            try
            {
                dgvAlanlar.DataSource = DatabaseHelper.ExecuteQuery("SELECT * FROM GOSTERI_ALANI ORDER BY AlanNo ASC");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Alanlar yüklenemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DgvAlanlar_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            DataGridViewRow row = dgvAlanlar.Rows[e.RowIndex];

            numAlanNo.Value = Convert.ToDecimal(row.Cells[0].Value);
            numAlanNo.Enabled = false;
            txtAlanAdi.Text = row.Cells[1].Value?.ToString();
            numKapasite.Value = Convert.ToDecimal(row.Cells[2].Value);
        }

        private void BtnEkle_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtAlanAdi.Text))
            {
                MessageBox.Show("Lütfen Alan Adı girin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                var sema = DatabaseHelper.ExecuteQuery("SELECT TOP 1 * FROM GOSTERI_ALANI");
                string c0 = sema.Columns[0].ColumnName;
                string c1 = sema.Columns[1].ColumnName;
                string c2 = sema.Columns[2].ColumnName;

                DatabaseHelper.ExecuteNonQuery($"INSERT INTO GOSTERI_ALANI ([{c0}], [{c1}], [{c2}]) VALUES (?, ?, ?)",
                    new OleDbParameter("@p1", (int)numAlanNo.Value),
                    new OleDbParameter("@p2", txtAlanAdi.Text.Trim()),
                    new OleDbParameter("@p3", (int)numKapasite.Value));

                MessageBox.Show("Gösteri alanı eklendi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                AlanlariListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ekleme hatası: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnGuncelle_Click(object sender, EventArgs e)
        {
            if (numAlanNo.Enabled)
            {
                MessageBox.Show("Lütfen tablodan güncellenecek alanı seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                var sema = DatabaseHelper.ExecuteQuery("SELECT TOP 1 * FROM GOSTERI_ALANI");
                string c0 = sema.Columns[0].ColumnName;
                string c1 = sema.Columns[1].ColumnName;
                string c2 = sema.Columns[2].ColumnName;

                DatabaseHelper.ExecuteNonQuery($"UPDATE GOSTERI_ALANI SET [{c1}] = ?, [{c2}] = ? WHERE [{c0}] = ?",
                    new OleDbParameter("@p1", txtAlanAdi.Text.Trim()),
                    new OleDbParameter("@p2", (int)numKapasite.Value),
                    new OleDbParameter("@p3", (int)numAlanNo.Value));

                MessageBox.Show("Gösteri alanı güncellendi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                AlanlariListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Güncelleme hatası: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnSil_Click(object sender, EventArgs e)
        {
            if (numAlanNo.Enabled)
            {
                MessageBox.Show("Lütfen tablodan silinecek alanı seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (MessageBox.Show("Seçili gösteri alanını silmek istediğinize emin misiniz?",
                "Onay", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;

            try
            {
                var sema = DatabaseHelper.ExecuteQuery("SELECT TOP 1 * FROM GOSTERI_ALANI");
                string c0 = sema.Columns[0].ColumnName;

                DatabaseHelper.ExecuteNonQuery($"DELETE FROM GOSTERI_ALANI WHERE [{c0}] = ?",
                    new OleDbParameter("@p1", (int)numAlanNo.Value));

                MessageBox.Show("Gösteri alanı silindi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                AlanlariListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Bu alana bağlı gösteri olduğu için silinemez:\n" + ex.Message,
                    "Referans Bütünlüğü Uyarısı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void FormuTemizle()
        {
            numAlanNo.Enabled = true;
            numAlanNo.Value = 4;
            txtAlanAdi.Clear();
            numKapasite.Value = 100;
        }
    }
}