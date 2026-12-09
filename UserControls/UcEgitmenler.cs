using System;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using System.Windows.Forms;
using ZooManagementApp.DataAccess;

namespace ZooManagementApp.UserControls
{
    public partial class UcEgitmenler : UserControl
    {
        private TextBox txtKimlikNo;
        private TextBox txtAd;
        private NumericUpDown numYas;
        private DataGridView dgvEgitmenler;

        private Label lblSeciliEgitmen;
        private TextBox txtTelefon;
        private ListBox lstTelefonlar;

        public UcEgitmenler()
        {
            InitializeComponent();
            ArayuzuOlustur();
            EgitmenleriListele();
        }

        private void ArayuzuOlustur()
        {
            this.BackColor = Color.FromArgb(241, 245, 249);
            this.Padding = new Padding(10);

            Panel solKart = new Panel
            {
                Dock = DockStyle.Left,
                Width = 350,
                BackColor = Color.White,
                Padding = new Padding(20)
            };

            Label lblFormBaslik = new Label
            {
                Text = "Eğitmen Bilgileri",
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Dock = DockStyle.Top,
                Height = 32
            };

            Panel formAlanlari = new Panel { Dock = DockStyle.Top, Height = 195 };
            txtKimlikNo = InputEkle(formAlanlari, "TC Kimlik No (11 Hane):", 5);
            txtKimlikNo.MaxLength = 11;
            txtAd = InputEkle(formAlanlari, "Ad Soyad:", 68);

            Label lblYas = EtiketOlustur("Yaş:", 131);
            numYas = new NumericUpDown
            {
                Location = new Point(0, 153),
                Width = 305,
                Font = new Font("Segoe UI", 10F),
                Minimum = 18,
                Maximum = 80,
                Value = 28
            };
            formAlanlari.Controls.AddRange(new Control[] { lblYas, numYas });

            Panel butonPaneli = new Panel { Dock = DockStyle.Top, Height = 100 };
            Button btnEkle = IslemButonu("Ekle", Color.FromArgb(16, 185, 129), new Point(0, 5), new Size(147, 38));
            Button btnGuncelle = IslemButonu("Güncelle", Color.FromArgb(59, 130, 246), new Point(158, 5), new Size(147, 38));
            Button btnSil = IslemButonu("Sil", Color.FromArgb(239, 68, 68), new Point(0, 52), new Size(147, 38));
            Button btnTemizle = IslemButonu("Temizle", Color.FromArgb(100, 116, 139), new Point(158, 52), new Size(147, 38));

            btnEkle.Click += BtnEkle_Click;
            btnGuncelle.Click += BtnGuncelle_Click;
            btnSil.Click += BtnSil_Click;
            btnTemizle.Click += (s, e) => FormuTemizle();
            butonPaneli.Controls.AddRange(new Control[] { btnEkle, btnGuncelle, btnSil, btnTemizle });

            Panel telefonPaneli = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(0, 12, 0, 0)
            };

            Label lblTelBaslik = new Label
            {
                Text = "İletişim Numaraları (Çok Değerli Nitelik)",
                Font = new Font("Segoe UI", 10.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Dock = DockStyle.Top,
                Height = 26
            };

            lblSeciliEgitmen = new Label
            {
                Text = "Tablodan bir eğitmen seçin...",
                Font = new Font("Segoe UI", 9F, FontStyle.Italic),
                ForeColor = Color.FromArgb(16, 185, 129),
                Dock = DockStyle.Top,
                Height = 22
            };

            Panel telEkleSatiri = new Panel { Dock = DockStyle.Top, Height = 36 };
            txtTelefon = new TextBox
            {
                Location = new Point(0, 4),
                Width = 175,
                Font = new Font("Segoe UI", 10F)
            };
            Button btnTelEkle = IslemButonu("+ Ekle", Color.FromArgb(16, 185, 129), new Point(182, 3), new Size(60, 29));
            Button btnTelSil = IslemButonu("Sil", Color.FromArgb(239, 68, 68), new Point(247, 3), new Size(58, 29));
            btnTelEkle.Click += BtnTelEkle_Click;
            btnTelSil.Click += BtnTelSil_Click;
            telEkleSatiri.Controls.AddRange(new Control[] { txtTelefon, btnTelEkle, btnTelSil });

            lstTelefonlar = new ListBox
            {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 10F),
                BorderStyle = BorderStyle.FixedSingle
            };

            telefonPaneli.Controls.Add(lstTelefonlar);
            telefonPaneli.Controls.Add(telEkleSatiri);
            telefonPaneli.Controls.Add(lblSeciliEgitmen);
            telefonPaneli.Controls.Add(lblTelBaslik);

            solKart.Controls.Add(telefonPaneli);
            solKart.Controls.Add(butonPaneli);
            solKart.Controls.Add(formAlanlari);
            solKart.Controls.Add(lblFormBaslik);

            // SAĞ PANEL
            Panel sagKart = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Padding = new Padding(20)
            };

            Panel ustBar = new Panel { Dock = DockStyle.Top, Height = 40 };

            Label lblListeBaslik = new Label
            {
                Text = "Kayıtlı Eğitmenler",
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
            btnExcel.Click += (s, e) => CsvExporter.DataGridViewToCsv(dgvEgitmenler, "Egitmen_Listesi");

            ustBar.Controls.Add(lblListeBaslik);
            ustBar.Controls.Add(btnExcel);

            Panel tabloBosluk = new Panel { Dock = DockStyle.Top, Height = 10 };

            dgvEgitmenler = new DataGridView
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

            dgvEgitmenler.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 41, 59);
            dgvEgitmenler.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvEgitmenler.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
            dgvEgitmenler.ColumnHeadersHeight = 38;
            dgvEgitmenler.DefaultCellStyle.Font = new Font("Segoe UI", 10F);
            dgvEgitmenler.DefaultCellStyle.ForeColor = Color.FromArgb(51, 65, 85);
            dgvEgitmenler.DefaultCellStyle.SelectionBackColor = Color.FromArgb(209, 250, 229);
            dgvEgitmenler.DefaultCellStyle.SelectionForeColor = Color.FromArgb(6, 78, 59);
            dgvEgitmenler.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
            dgvEgitmenler.RowTemplate.Height = 34;
            dgvEgitmenler.CellClick += DgvEgitmenler_CellClick;

            sagKart.Controls.Add(dgvEgitmenler);
            sagKart.Controls.Add(tabloBosluk);
            sagKart.Controls.Add(ustBar);

            Panel ortaBosluk = new Panel { Dock = DockStyle.Left, Width = 18 };
            this.Controls.Add(sagKart);
            this.Controls.Add(ortaBosluk);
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

        private TextBox InputEkle(Panel parent, string etiket, int y)
        {
            Label lbl = EtiketOlustur(etiket, y);
            TextBox txt = new TextBox
            {
                Location = new Point(0, y + 22),
                Width = 305,
                Font = new Font("Segoe UI", 10F)
            };
            parent.Controls.Add(lbl);
            parent.Controls.Add(txt);
            return txt;
        }

        private Button IslemButonu(string metin, Color renk, Point konum, Size boyut)
        {
            Button btn = new Button
            {
                Text = metin,
                BackColor = renk,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Location = konum,
                Size = boyut,
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            return btn;
        }

        private void EgitmenleriListele()
        {
            try
            {
                dgvEgitmenler.DataSource = DatabaseHelper.ExecuteQuery(
                    "SELECT KimlikNo AS [TC Kimlik No], Ad AS [Ad Soyad], Yas AS [Yaş] FROM EGITMEN ORDER BY Ad ASC");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Eğitmenler listelenemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DgvEgitmenler_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            DataGridViewRow row = dgvEgitmenler.Rows[e.RowIndex];

            txtKimlikNo.Text = row.Cells["TC Kimlik No"].Value?.ToString();
            txtKimlikNo.Enabled = false;
            txtAd.Text = row.Cells["Ad Soyad"].Value?.ToString();
            numYas.Value = Convert.ToDecimal(row.Cells["Yaş"].Value);

            lblSeciliEgitmen.Text = "Seçili: " + txtAd.Text;
            TelefonlariListele(txtKimlikNo.Text);
        }

        private void TelefonlariListele(string kimlikNo)
        {
            lstTelefonlar.Items.Clear();
            try
            {
                DataTable dt = DatabaseHelper.ExecuteQuery(
                    "SELECT * FROM EGITMEN_TELEFON WHERE KimlikNo = ?",
                    new OleDbParameter("@p1", kimlikNo));

                foreach (DataRow r in dt.Rows)
                {
                    if (dt.Columns.Count > 1)
                        lstTelefonlar.Items.Add(r[1].ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Telefonlar yüklenemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnEkle_Click(object sender, EventArgs e)
        {
            if (txtKimlikNo.Text.Trim().Length != 11 || string.IsNullOrWhiteSpace(txtAd.Text))
            {
                MessageBox.Show("Lütfen 11 haneli TC Kimlik No ve Ad Soyad girin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                DatabaseHelper.ExecuteNonQuery("INSERT INTO EGITMEN (KimlikNo, Ad, Yas) VALUES (?, ?, ?)",
                    new OleDbParameter("@p1", txtKimlikNo.Text.Trim()),
                    new OleDbParameter("@p2", txtAd.Text.Trim()),
                    new OleDbParameter("@p3", (int)numYas.Value));

                MessageBox.Show("Eğitmen eklendi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                EgitmenleriListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ekleme hatası: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnGuncelle_Click(object sender, EventArgs e)
        {
            if (txtKimlikNo.Enabled || string.IsNullOrWhiteSpace(txtKimlikNo.Text))
            {
                MessageBox.Show("Lütfen tablodan güncellenecek eğitmeni seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                DatabaseHelper.ExecuteNonQuery("UPDATE EGITMEN SET Ad = ?, Yas = ? WHERE KimlikNo = ?",
                    new OleDbParameter("@p1", txtAd.Text.Trim()),
                    new OleDbParameter("@p2", (int)numYas.Value),
                    new OleDbParameter("@p3", txtKimlikNo.Text.Trim()));

                MessageBox.Show("Eğitmen güncellendi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                EgitmenleriListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Güncelleme hatası: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnSil_Click(object sender, EventArgs e)
        {
            if (txtKimlikNo.Enabled || string.IsNullOrWhiteSpace(txtKimlikNo.Text))
            {
                MessageBox.Show("Lütfen tablodan silinecek eğitmeni seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (MessageBox.Show(txtAd.Text + " adlı eğitmeni silmek istediğinize emin misiniz?",
                "Onay", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;

            try
            {
                DatabaseHelper.ExecuteNonQuery("DELETE FROM EGITMEN WHERE KimlikNo = ?",
                    new OleDbParameter("@p1", txtKimlikNo.Text.Trim()));

                MessageBox.Show("Eğitmen silindi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                EgitmenleriListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Bu eğitmene bağlı hayvan, gösteri veya telefon kaydı olduğu için silinemez:\n" + ex.Message,
                    "Referans Bütünlüğü Uyarısı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void BtnTelEkle_Click(object sender, EventArgs e)
        {
            if (txtKimlikNo.Enabled || string.IsNullOrWhiteSpace(txtTelefon.Text))
            {
                MessageBox.Show("Önce tablodan bir eğitmen seçip telefon numarası yazın.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                DataTable sema = DatabaseHelper.ExecuteQuery("SELECT TOP 1 * FROM EGITMEN_TELEFON");
                string telSutunAdi = sema.Columns[1].ColumnName;

                DatabaseHelper.ExecuteNonQuery($"INSERT INTO EGITMEN_TELEFON (KimlikNo, [{telSutunAdi}]) VALUES (?, ?)",
                    new OleDbParameter("@p1", txtKimlikNo.Text.Trim()),
                    new OleDbParameter("@p2", txtTelefon.Text.Trim()));

                txtTelefon.Clear();
                TelefonlariListele(txtKimlikNo.Text.Trim());
            }
            catch (Exception ex)
            {
                MessageBox.Show("Telefon eklenemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnTelSil_Click(object sender, EventArgs e)
        {
            if (txtKimlikNo.Enabled || lstTelefonlar.SelectedItem == null)
            {
                MessageBox.Show("Silmek için listeden bir telefon numarası seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                DataTable sema = DatabaseHelper.ExecuteQuery("SELECT TOP 1 * FROM EGITMEN_TELEFON");
                string telSutunAdi = sema.Columns[1].ColumnName;

                DatabaseHelper.ExecuteNonQuery($"DELETE FROM EGITMEN_TELEFON WHERE KimlikNo = ? AND [{telSutunAdi}] = ?",
                    new OleDbParameter("@p1", txtKimlikNo.Text.Trim()),
                    new OleDbParameter("@p2", lstTelefonlar.SelectedItem.ToString()));

                TelefonlariListele(txtKimlikNo.Text.Trim());
            }
            catch (Exception ex)
            {
                MessageBox.Show("Telefon silinemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FormuTemizle()
        {
            txtKimlikNo.Clear();
            txtKimlikNo.Enabled = true;
            txtAd.Clear();
            numYas.Value = 28;
            txtTelefon.Clear();
            lstTelefonlar.Items.Clear();
            lblSeciliEgitmen.Text = "Tablodan bir eğitmen seçin...";
        }
    }
}