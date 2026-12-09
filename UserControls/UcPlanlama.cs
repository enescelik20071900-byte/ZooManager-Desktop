using System;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using System.Windows.Forms;
using ZooManagementApp.DataAccess;

namespace ZooManagementApp.UserControls
{
    public partial class UcPlanlama : UserControl
    {
        private ComboBox cmbGosteri;
        private ComboBox cmbHayvan;
        private ComboBox cmbEgitmen;
        private ComboBox cmbAlan;
        private DataGridView dgvHayvanAtama;
        private DataGridView dgvEgitmenAtama;
        private DataGridView dgvAlanAtama;

        public UcPlanlama()
        {
            InitializeComponent();
            ArayuzuOlustur();
            ComboVerileriniYukle();
            TumAtamalariListele();
        }

        private void ArayuzuOlustur()
        {
            this.BackColor = Color.FromArgb(241, 245, 249);
            this.Padding = new Padding(10);

            Panel ustKart = new Panel
            {
                Dock = DockStyle.Top,
                Height = 145,
                BackColor = Color.White,
                Padding = new Padding(20)
            };

            Label lblSecim = Etiket("1. Gösteri Seç:", 20, 15);
            cmbGosteri = new ComboBox { Location = new Point(20, 38), Width = 240, Font = new Font("Segoe UI", 10F), DropDownStyle = ComboBoxStyle.DropDownList };

            Label lblHayvan = Etiket("2. Hayvan Ata:", 285, 15);
            cmbHayvan = new ComboBox { Location = new Point(285, 38), Width = 190, Font = new Font("Segoe UI", 10F), DropDownStyle = ComboBoxStyle.DropDownList };
            Button btnHayvanAta = MiniButon("Hayvan Ekle", Color.FromArgb(16, 185, 129), new Point(285, 76), 190);
            btnHayvanAta.Click += (s, e) => IliskiEkle("HAYVAN_GOSTERI", cmbHayvan.SelectedValue, cmbGosteri.SelectedValue);

            Label lblEgitmen = Etiket("3. Eğitmen Ata:", 500, 15);
            cmbEgitmen = new ComboBox { Location = new Point(500, 38), Width = 190, Font = new Font("Segoe UI", 10F), DropDownStyle = ComboBoxStyle.DropDownList };
            Button btnEgitmenAta = MiniButon("Eğitmen Ekle", Color.FromArgb(59, 130, 246), new Point(500, 76), 190);
            btnEgitmenAta.Click += (s, e) => IliskiEkle("EGITMEN_GOSTERI", cmbEgitmen.SelectedValue, cmbGosteri.SelectedValue);

            Label lblAlan = Etiket("4. Alan Ata:", 715, 15);
            cmbAlan = new ComboBox { Location = new Point(715, 38), Width = 190, Font = new Font("Segoe UI", 10F), DropDownStyle = ComboBoxStyle.DropDownList };
            Button btnAlanAta = MiniButon("Alan Ekle", Color.FromArgb(139, 92, 246), new Point(715, 76), 190);
            btnAlanAta.Click += (s, e) => IliskiEkle("GOSTERI_ALAN", cmbGosteri.SelectedValue, cmbAlan.SelectedValue);

            ustKart.Controls.AddRange(new Control[]
            {
                lblSecim, cmbGosteri,
                lblHayvan, cmbHayvan, btnHayvanAta,
                lblEgitmen, cmbEgitmen, btnEgitmenAta,
                lblAlan, cmbAlan, btnAlanAta
            });

            TableLayoutPanel altGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 3,
                RowCount = 1
            };
            for (int i = 0; i < 3; i++)
                altGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.33F));

            altGrid.Controls.Add(TabloKartiOlustur("Gösteri – Hayvan Eşleşmeleri", out dgvHayvanAtama, "HAYVAN_GOSTERI"), 0, 0);
            altGrid.Controls.Add(TabloKartiOlustur("Gösteri – Eğitmen Eşleşmeleri", out dgvEgitmenAtama, "EGITMEN_GOSTERI"), 1, 0);
            altGrid.Controls.Add(TabloKartiOlustur("Gösteri – Alan Eşleşmeleri", out dgvAlanAtama, "GOSTERI_ALAN"), 2, 0);

            Panel bosluk = new Panel { Dock = DockStyle.Top, Height = 18 };
            this.Controls.Add(altGrid);
            this.Controls.Add(bosluk);
            this.Controls.Add(ustKart);
        }

        private Panel TabloKartiOlustur(string baslik, out DataGridView dgv, string tabloAdi)
        {
            Panel kart = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(6),
                Padding = new Padding(15)
            };

            Label lbl = new Label
            {
                Text = baslik,
                Font = new Font("Segoe UI", 10.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Dock = DockStyle.Top,
                Height = 32
            };

            DataGridView grid = new DataGridView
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

            grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 41, 59);
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9.5F, FontStyle.Bold);
            grid.ColumnHeadersHeight = 34;
            grid.DefaultCellStyle.Font = new Font("Segoe UI", 9.5F);
            grid.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
            grid.RowTemplate.Height = 30;

            Button btnSeciliSil = MiniButon("Seçili Eşleşmeyi Kaldır", Color.FromArgb(239, 68, 68), new Point(0, 0), 100);
            btnSeciliSil.Dock = DockStyle.Bottom;
            btnSeciliSil.Height = 34;
            btnSeciliSil.Click += (s, e) => IliskiSil(tabloAdi, grid);

            kart.Controls.Add(grid);
            kart.Controls.Add(btnSeciliSil);
            kart.Controls.Add(lbl);
            dgv = grid;
            return kart;
        }

        private Label Etiket(string metin, int x, int y)
        {
            return new Label
            {
                Text = metin,
                Location = new Point(x, y),
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(71, 85, 105)
            };
        }

        private Button MiniButon(string metin, Color renk, Point konum, int genislik)
        {
            Button btn = new Button
            {
                Text = metin,
                BackColor = renk,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Location = konum,
                Size = new Size(genislik, 34),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            return btn;
        }

        private void ComboVerileriniYukle()
        {
            try
            {
                DataTable dtGosteri = DatabaseHelper.ExecuteQuery("SELECT GosteriNo, Ad FROM GOSTERI ORDER BY GosteriNo ASC");
                cmbGosteri.DataSource = dtGosteri;
                cmbGosteri.DisplayMember = "Ad";
                cmbGosteri.ValueMember = "GosteriNo";

                DataTable dtHayvan = DatabaseHelper.ExecuteQuery("SELECT HayvanKod, Ad FROM HAYVAN ORDER BY Ad ASC");
                cmbHayvan.DataSource = dtHayvan;
                cmbHayvan.DisplayMember = "Ad";
                cmbHayvan.ValueMember = "HayvanKod";

                DataTable dtEgitmen = DatabaseHelper.ExecuteQuery("SELECT KimlikNo, Ad FROM EGITMEN ORDER BY Ad ASC");
                cmbEgitmen.DataSource = dtEgitmen;
                cmbEgitmen.DisplayMember = "Ad";
                cmbEgitmen.ValueMember = "KimlikNo";

                DataTable dtAlan = DatabaseHelper.ExecuteQuery("SELECT AlanNo, Adres FROM GOSTERI_ALANI ORDER BY AlanNo ASC");
                cmbAlan.DataSource = dtAlan;
                cmbAlan.DisplayMember = "Adres";
                cmbAlan.ValueMember = "AlanNo";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Listeler yüklenemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void TumAtamalariListele()
        {
            try
            {
                dgvHayvanAtama.DataSource = DatabaseHelper.ExecuteQuery(
                    @"SELECT HG.HayvanKod, HG.GosteriNo, H.Ad AS [Hayvan], G.Ad AS [Gösteri]
                      FROM (HAYVAN_GOSTERI HG
                      INNER JOIN HAYVAN H ON HG.HayvanKod = H.HayvanKod)
                      INNER JOIN GOSTERI G ON HG.GosteriNo = G.GosteriNo");
                dgvHayvanAtama.Columns["HayvanKod"].Visible = false;
                dgvHayvanAtama.Columns["GosteriNo"].Visible = false;

                dgvEgitmenAtama.DataSource = DatabaseHelper.ExecuteQuery(
                    @"SELECT EG.KimlikNo, EG.GosteriNo, E.Ad AS [Eğitmen], G.Ad AS [Gösteri]
                      FROM (EGITMEN_GOSTERI EG
                      INNER JOIN EGITMEN E ON EG.KimlikNo = E.KimlikNo)
                      INNER JOIN GOSTERI G ON EG.GosteriNo = G.GosteriNo");
                dgvEgitmenAtama.Columns["KimlikNo"].Visible = false;
                dgvEgitmenAtama.Columns["GosteriNo"].Visible = false;

                dgvAlanAtama.DataSource = DatabaseHelper.ExecuteQuery(
                    @"SELECT GA.GosteriNo, GA.AlanNo, G.Ad AS [Gösteri], A.Adres AS [Alan]
                      FROM (GOSTERI_ALAN GA
                      INNER JOIN GOSTERI G ON GA.GosteriNo = G.GosteriNo)
                      INNER JOIN GOSTERI_ALANI A ON GA.AlanNo = A.AlanNo");
                dgvAlanAtama.Columns["GosteriNo"].Visible = false;
                dgvAlanAtama.Columns["AlanNo"].Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Atamalar yüklenemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void IliskiEkle(string tabloAdi, object deger1, object deger2)
        {
            if (deger1 == null || deger2 == null) return;
            try
            {
                DataTable sema = DatabaseHelper.ExecuteQuery($"SELECT TOP 1 * FROM [{tabloAdi}]");
                string c0 = sema.Columns[0].ColumnName;
                string c1 = sema.Columns[1].ColumnName;

                DatabaseHelper.ExecuteNonQuery($"INSERT INTO [{tabloAdi}] ([{c0}], [{c1}]) VALUES (?, ?)",
                    new OleDbParameter("@p1", deger1),
                    new OleDbParameter("@p2", deger2));

                TumAtamalariListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Bu eşleşme zaten mevcut veya eklenemedi:\n" + ex.Message, "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void IliskiSil(string tabloAdi, DataGridView grid)
        {
            if (grid.CurrentRow == null) return;
            try
            {
                string c0 = grid.Columns[0].Name;
                string c1 = grid.Columns[1].Name;
                object v0 = grid.CurrentRow.Cells[0].Value;
                object v1 = grid.CurrentRow.Cells[1].Value;

                DatabaseHelper.ExecuteNonQuery($"DELETE FROM [{tabloAdi}] WHERE [{c0}] = ? AND [{c1}] = ?",
                    new OleDbParameter("@p1", v0),
                    new OleDbParameter("@p2", v1));

                TumAtamalariListele();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Silme hatası: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}