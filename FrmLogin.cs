using System;
using System.Drawing;
using System.Windows.Forms;
using ZooManagementApp.DataAccess;

namespace ZooManagementApp
{
    public partial class FrmLogin : Form
    {
        private TextBox txtKullanici, txtSifre;
        private Button btnGiris;

        public FrmLogin()
        {
            InitializeComponent();
            TasarimiOlustur();
        }

        private void TasarimiOlustur()
        {
            this.Text = "Zoo Manager — Sistem Girişi";
            this.Size = new Size(420, 470);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.BackColor = Color.FromArgb(15, 23, 42); // Koyu kurumsal arka plan

            Panel pnlKart = new Panel
            {
                Size = new Size(340, 360),
                Location = new Point(32, 35),
                BackColor = Color.White
            };

            Panel ustSerit = new Panel
            {
                Dock = DockStyle.Top,
                Height = 6,
                BackColor = Color.FromArgb(16, 185, 129)
            };
            pnlKart.Controls.Add(ustSerit);

            Label lblLogo = new Label
            {
                Text = "ZOO MANAGER",
                Font = new Font("Segoe UI", 16, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Location = new Point(28, 30),
                AutoSize = true
            };
            pnlKart.Controls.Add(lblLogo);

            Label lblAlt = new Label
            {
                Text = "Hayvanat Bahçesi Yönetim Sistemi",
                Font = new Font("Segoe UI", 9.5f),
                ForeColor = Color.FromArgb(100, 116, 139),
                Location = new Point(30, 62),
                AutoSize = true
            };
            pnlKart.Controls.Add(lblAlt);

            Label lblKul = new Label
            {
                Text = "Kullanıcı Adı",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 65, 85),
                Location = new Point(30, 108),
                AutoSize = true
            };
            pnlKart.Controls.Add(lblKul);

            txtKullanici = new TextBox
            {
                Location = new Point(30, 132),
                Size = new Size(280, 30),
                Font = new Font("Segoe UI", 11f),
                Text = "admin"
            };
            pnlKart.Controls.Add(txtKullanici);

            Label lblSif = new Label
            {
                Text = "Parola",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 65, 85),
                Location = new Point(30, 175),
                AutoSize = true
            };
            pnlKart.Controls.Add(lblSif);

            txtSifre = new TextBox
            {
                Location = new Point(30, 199),
                Size = new Size(280, 30),
                Font = new Font("Segoe UI", 11f),
                UseSystemPasswordChar = true,
                Text = "1234"
            };
            pnlKart.Controls.Add(txtSifre);

            btnGiris = new Button
            {
                Text = "Giriş Yap",
                Location = new Point(30, 250),
                Size = new Size(280, 42),
                BackColor = Color.FromArgb(16, 185, 129),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10.5f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnGiris.FlatAppearance.BorderSize = 0;
            btnGiris.Click += BtnGiris_Click;
            pnlKart.Controls.Add(btnGiris);

            Label lblBilgi = new Label
            {
                Text = "Demo: admin / 1234  •  personel / 1234",
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.FromArgb(148, 163, 184),
                Location = new Point(30, 312),
                AutoSize = true
            };
            pnlKart.Controls.Add(lblBilgi);

            this.Controls.Add(pnlKart);
            this.AcceptButton = btnGiris;
        }

        private void BtnGiris_Click(object sender, EventArgs e)
        {
            try
            {
                if (SecurityHelper.GirisYap(txtKullanici.Text.Trim(), txtSifre.Text))
                {
                    this.DialogResult = DialogResult.OK;
                    this.Close();
                }
                else
                {
                    MessageBox.Show("Kullanıcı adı veya parola hatalı!", "Giriş Başarısız",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Veritabanı bağlantı hatası: " + ex.Message, "Hata",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}