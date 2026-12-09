using System;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using System.Windows.Forms;
using ZooManagementApp.DataAccess;

namespace ZooManagementApp.UserControls
{
    public partial class UcHayvanlar : UserControl
    {
        private TextBox txtKod;
        private TextBox txtAd;
        private TextBox txtIrk;
        private ComboBox cmbCinsiyet;
        private NumericUpDown numYas;
        private ComboBox cmbEgitmen;
        private TextBox txtArama;
        private DataGridView dgvHayvanlar;

        public UcHayvanlar()
        {
            InitializeComponent();
            ArayuzuOlustur();
            EgitmenleriYukle();
            HayvanlariListele();
        }

        private void ArayuzuOlustur()
        {
            this.BackColor = Color.FromArgb(241, 245, 249);
            this.Padding = new Padding(10);

            // SOL PANEL: Kayıt / Düzenleme Formu Kartı
            Panel solKart = new Panel
            {
                Dock = DockStyle.Left,
                Width = 340,
                BackColor = Color.White,
                Padding = new Padding(20)
            };

            Label lblFormBaslik = new Label
            {
                Text = "Hayvan Bilgileri",
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Dock = DockStyle.Top,
                Height = 35
            };

            Panel formAlanlari = new Panel
            {
                Dock = DockStyle.Top,
                Height = 390
            };

            txtKod = InputEkle(formAlanlari, "Hayvan Kodu (Örn: H007):", 5);
            txtAd = InputEkle(formAlanlari, "Hayvan Adı:", 68);
            txtIrk = InputEkle(formAlanlari, "Irk / Tür:", 131);

            Label lblCinsiyet = EtiketOlustur("Cinsiyet:", 194);
            cmbCinsiyet = new ComboBox
            {
                Location = new Point(0, 216),
                Width = 295,
                Font = new Font("Segoe UI", 10F),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            cmbCinsiyet.Items.AddRange(new object[] { "Dişi", "Erkek" });
            cmbCinsiyet.SelectedIndex = 0;

            Label lblYas = EtiketOlustur("Yaş:", 257);
            numYas = new NumericUpDown
            {
                Location = new Point(0, 279),
                Width = 295,
                Font = new Font("Segoe UI", 10F),
                Minimum = 0,
                Maximum = 100,
                Value = 1
            };

            Label lblEgitmen = EtiketOlustur("Sorumlu Eğitmen:", 320);
            cmbEgitmen = new ComboBox
            {
                Location = new Point(0, 342),
                Width = 295,
                Font = new Font("Segoe UI", 10F),
                DropDownStyle = ComboBoxStyle.DropDownList
            };

            formAlanlari.Controls.AddRange(new Control[] { lblCinsiyet, cmbCinsiyet, lblYas, numYas, lblEgitmen, cmbEgitmen });

            // Buton Grubu
            Panel butonPaneli = new Panel
            {
                Dock = DockStyle.Top,
                Height = 110
            };

            Button btnEkle = IslemButonu("Ekle", Color.FromArgb(16, 185, 129), new Point(0, 10), new Size(142, 40));
            Button btnGuncelle = IslemButonu("Güncelle", Color.FromArgb(59, 130, 246), new Point(153, 10), new Size(142, 40));
            Button btnSil = IslemButonu("Sil", Color.FromArgb(239, 68, 68), new Point(0, 60), new Size(142, 40));
            Button btnTemizle = IslemButonu("Formu Temizle", Color.FromArgb(100, 116, 139), new Point(153, 60), new Size(142, 40));

            btnEkle.Click += BtnEkle_Click;
            btnGuncelle.Click += BtnGuncelle_Click;
            btnSil.Click += BtnSil_Click;
            btnTemizle.Click += (s, e) => FormuTemizle();

            butonPaneli.Controls.AddRange(new Control[] { btnEkle, btnGuncelle, btnSil, btnTemizle });

            solKart.Controls.Add(butonPaneli);
            solKart.Controls.Add(formAlanlari);
            solKart.Controls.Add(lblFormBaslik);

            // SAĞ PANEL: Arama Kutusu + Excel Aktar + Tablo Kartı
            Panel sagKart = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Padding = new Padding(20)
            };

            Panel aramaBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 40
            };

            Label lblListeBaslik = new Label
            {
                Text = "Kayıtlı Hayvanlar",
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Dock = DockStyle.Left,
                Width = 185,
                TextAlign = ContentAlignment.MiddleLeft
            };

            txtArama = new TextBox
            {
                Dock = DockStyle.Right,
                Width = 190,
                Font = new Font("Segoe UI", 10F)
            };

            Label lblAra = new Label
            {
                Text = "Ara (Ad / Irk / Kod): ",
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(100, 116, 139),
                Dock = DockStyle.Right,
                Width = 135,
                TextAlign = ContentAlignment.MiddleRight
            };
            txtArama.TextChanged += (s, e) => HayvanlariListele(txtArama.Text.Trim());

            Panel araBosluk = new Panel { Dock = DockStyle.Right, Width = 12 };

            Button btnHayvanExcel = new Button
            {
                Text = "Excel Aktar",
                Dock = DockStyle.Right,
                Width = 115,
                BackColor = Color.FromArgb(16, 185, 129),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnHayvanExcel.FlatAppearance.BorderSize = 0;
            btnHayvanExcel.Click += (s, e) => CsvExporter.DataGridViewToCsv(dgvHayvanlar, "Hayvan_Listesi");

            aramaBar.Controls.Add(lblListeBaslik);
            aramaBar.Controls.Add(txtArama);
            aramaBar.Controls.Add(lblAra);
            aramaBar.Controls.Add(araBosluk);
            aramaBar.Controls.Add(btnHayvanExcel);

            dgvHayvanlar = new DataGridView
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

            dgvHayvanlar.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 41, 59);
            dgvHayvanlar.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvHayvanlar.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
            dgvHayvanlar.ColumnHeadersHeight = 38;
            dgvHayvanlar.DefaultCellStyle.Font = new Font("Segoe UI", 10F);
            dgvHayvanlar.DefaultCellStyle.ForeColor = Color.FromArgb(51, 65, 85);
            dgvHayvanlar.DefaultCellStyle.SelectionBackColor = Color.FromArgb(209, 250, 229);
            dgvHayvanlar.DefaultCellStyle.SelectionForeColor = Color.FromArgb(6, 78, 59);
            dgvHayvanlar.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
            dgvHayvanlar.RowTemplate.Height = 34;
            dgvHayvanlar.CellClick += DgvHayvanlar_CellClick;

            Panel tabloBosluk = new Panel { Dock = DockStyle.Top, Height = 12 };
            sagKart.Controls.Add(dgvHayvanlar);
            sagKart.Controls.Add(tabloBosluk);
            sagKart.Controls.Add(aramaBar);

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
                Width = 295,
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
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                Location = konum,
                Size = boyut,
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            return btn;
        }

        private void EgitmenleriYukle()
        {
            try
            {
                DataTable dt = DatabaseHelper.ExecuteQuery("SELECT KimlikNo, Ad FROM EGITMEN ORDER BY Ad ASC");
                cmbEgitmen.DataSource = dt;
                cmbEgitmen.DisplayMember = "Ad";
                cmbEgitmen.ValueMember = "KimlikNo";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Eğitmen listesi yüklenemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void HayvanlariListele(string filtre = "")
        {
            try
            {
                string sql = @"SELECT H.HayvanKod, H.Ad, H.Irk, H.Cinsiyet, H.Yas, H.KimlikNo, E.Ad AS EgitmenAdi
                               FROM HAYVAN H
                               INNER JOIN EGITMEN E ON H.KimlikNo = E.KimlikNo";

                if (!string.IsNullOrEmpty(filtre))
                {
                    sql += " WHERE H.Ad LIKE ? OR H.Irk LIKE ? OR H.HayvanKod LIKE ?";
                    string aranan = "%" + filtre + "%";
                    dgvHayvanlar.DataSource = DatabaseHelper.ExecuteQuery(sql + " ORDER BY H.HayvanKod ASC",
                        new OleDbParameter("@p1", aranan),
                        new OleDbParameter("@p2", aranan),
                        new OleDbParameter("@p3", aranan));
                }
                else
                {
                    dgvHayvanlar.DataSource = DatabaseHelper.ExecuteQuery(sql + " ORDER BY H.HayvanKod ASC");
                }

                if (dgvHayvanlar.Columns.Contains("KimlikNo"))
                    dgvHayvanlar.Columns["KimlikNo"].Visible = false;
                if (dgvHayvanlar.Columns.Contains("HayvanKod"))
                    dgvHayvanlar.Columns["HayvanKod"].HeaderText = "Kod";
                if (dgvHayvanlar.Columns.Contains("EgitmenAdi"))
                    dgvHayvanlar.Columns["EgitmenAdi"].HeaderText = "Sorumlu Eğitmen";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hayvan listesi yüklenirken hata: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DgvHayvanlar_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            DataGridViewRow row = dgvHayvanlar.Rows[e.RowIndex];

            txtKod.Text = row.Cells["HayvanKod"].Value?.ToString();
            txtKod.Enabled = false;
            txtAd.Text = row.Cells["Ad"].Value?.ToString();
            txtIrk.Text = row.Cells["Irk"].Value?.ToString();
            cmbCinsiyet.SelectedItem = row.Cells["Cinsiyet"].Value?.ToString();
            numYas.Value = Convert.ToDecimal(row.Cells["Yas"].Value);
            cmbEgitmen.SelectedValue = row.Cells["KimlikNo"].Value?.ToString();
        }

        private void BtnEkle_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtKod.Text) || string.IsNullOrWhiteSpace(txtAd.Text) || cmbEgitmen.SelectedValue == null)
            {
                MessageBox.Show("Lütfen Hayvan Kodu, Adı ve Eğitmen alanlarını doldurun.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                string sql = "INSERT INTO HAYVAN (HayvanKod, Ad, Irk, Cinsiyet, Yas, KimlikNo) VALUES (?, ?, ?, ?, ?, ?)";
                DatabaseHelper.ExecuteNonQuery(sql,
                    new OleDbParameter("@p1", txtKod.Text.Trim().ToUpper()),
                    new OleDbParameter("@p2", txtAd.Text.Trim()),
                    new OleDbParameter("@p3", txtIrk.Text.Trim()),
                    new OleDbParameter("@p4", cmbCinsiyet.SelectedItem.ToString()),
                    new OleDbParameter("@p5", (int)numYas.Value),
                    new OleDbParameter("@p6", cmbEgitmen.SelectedValue.ToString()));

                MessageBox.Show("Hayvan kaydı başarıyla eklendi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                HayvanlariListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ekleme sırasında hata (Aynı kod zaten kayıtlı olabilir): " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnGuncelle_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtKod.Text))
            {
                MessageBox.Show("Lütfen tablodan güncellenecek hayvanı seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                string sql = "UPDATE HAYVAN SET Ad = ?, Irk = ?, Cinsiyet = ?, Yas = ?, KimlikNo = ? WHERE HayvanKod = ?";
                int etkilenen = DatabaseHelper.ExecuteNonQuery(sql,
                    new OleDbParameter("@p1", txtAd.Text.Trim()),
                    new OleDbParameter("@p2", txtIrk.Text.Trim()),
                    new OleDbParameter("@p3", cmbCinsiyet.SelectedItem.ToString()),
                    new OleDbParameter("@p4", (int)numYas.Value),
                    new OleDbParameter("@p5", cmbEgitmen.SelectedValue.ToString()),
                    new OleDbParameter("@p6", txtKod.Text.Trim()));

                if (etkilenen > 0)
                {
                    MessageBox.Show("Hayvan kaydı güncellendi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    FormuTemizle();
                    HayvanlariListele();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Güncelleme hatası: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnSil_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtKod.Text))
            {
                MessageBox.Show("Lütfen tablodan silinecek hayvanı seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult onay = MessageBox.Show(txtKod.Text + " kodlu hayvanı silmek istediğinize emin misiniz?",
                "Silme Onayı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (onay != DialogResult.Yes) return;

            try
            {
                string sql = "DELETE FROM HAYVAN WHERE HayvanKod = ?";
                DatabaseHelper.ExecuteNonQuery(sql, new OleDbParameter("@p1", txtKod.Text.Trim()));

                MessageBox.Show("Hayvan kaydı silindi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                FormuTemizle();
                HayvanlariListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Bu hayvan bir gösteriye bağlı olduğu için silinemez: " + ex.Message, "Referans Bütünlüğü Uyarısı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void FormuTemizle()
        {
            txtKod.Clear();
            txtKod.Enabled = true;
            txtAd.Clear();
            txtIrk.Clear();
            cmbCinsiyet.SelectedIndex = 0;
            numYas.Value = 1;
            if (cmbEgitmen.Items.Count > 0) cmbEgitmen.SelectedIndex = 0;
        }
    }
}