using System;
using System.Drawing;
using System.Windows.Forms;
using ZooManagementApp.UserControls;

namespace ZooManagementApp
{
    public partial class Form1 : Form
    {
        private Panel pnlSolMenu;
        private Panel pnlUstBar;
        private Panel pnlIcerik;
        private Label lblSayfaBaslik;
        private Button aktifButon;

        public Form1()
        {
            InitializeComponent();
            AnaPencereyiKur();
            this.Text = $"Hayvanat Bahçesi Yönetim Sistemi  |  Kullanıcı: {DataAccess.SecurityHelper.AktifKullanici} ({DataAccess.SecurityHelper.AktifRol})";

            if (DataAccess.SecurityHelper.AktifRol == "Personel")
            {
                // Sol menüdeki Eğitmen ve Alan butonlarının adına göre kilitleme
                foreach (Control ctrl in this.Controls)
                    YetkiUygula(ctrl);
            }
        }
        private void YetkiUygula(Control parent)
        {
            foreach (Control c in parent.Controls)
            {
                if (c is Button btn && (btn.Text.Contains("Eğitmen") || btn.Text.Contains("Alan")))
                {
                    btn.Enabled = false;
                    btn.Text += " 🔒";
                    btn.BackColor = Color.FromArgb(30, 41, 59);
                }
                if (c.HasChildren)
                    YetkiUygula(c);
            }
        }

        private void AnaPencereyiKur()
        {
            // Eski form kontrollerini temizleyip modern düzeni kuruyoruz
            this.Controls.Clear();
         
            this.WindowState = FormWindowState.Maximized;
            this.MinimumSize = new Size(1100, 680);
            this.BackColor = Color.FromArgb(241, 245, 249);

            // Sol Menü Paneli
            pnlSolMenu = new Panel
            {
                Dock = DockStyle.Left,
                Width = 240,
                BackColor = Color.FromArgb(15, 23, 42)
            };

            // Marka / Başlık Kutusu
            Panel pnlLogo = new Panel
            {
                Dock = DockStyle.Top,
                Height = 85,
                BackColor = Color.FromArgb(6, 78, 59),
                Padding = new Padding(18, 15, 10, 10)
            };
            Label lblMarka = new Label
            {
                Text = "ZOO MANAGER",
                Font = new Font("Segoe UI", 14F, FontStyle.Bold),
                ForeColor = Color.White,
                Dock = DockStyle.Top,
                Height = 30
            };
            Label lblAltMarka = new Label
            {
                Text = "Hayvanat Bahçesi Yönetimi",
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.FromArgb(167, 243, 208),
                Dock = DockStyle.Fill
            };
            pnlLogo.Controls.Add(lblAltMarka);
            pnlLogo.Controls.Add(lblMarka);

            // Menü Butonları (DockStyle.Top olduğu için alttan üste doğru ekliyoruz)
            Button btnPlanlama = MenuButonuOlustur("  Gösteri Planlama");
            Button btnAlanlar = MenuButonuOlustur("  Gösteri Alanları");
            Button btnGosteriler = MenuButonuOlustur("  Gösteri Yönetimi");
            Button btnEgitmenler = MenuButonuOlustur("  Eğitmen Yönetimi");
            Button btnHayvanlar = MenuButonuOlustur("  Hayvan Yönetimi");
            Button btnDashboard = MenuButonuOlustur("  Ana Sayfa (Özet)");

            btnDashboard.Click += (s, e) => SayfaAc(btnDashboard, new UcDashboard(), "Genel Bakış ve Canlı İstatistikler");
            btnHayvanlar.Click += (s, e) => SayfaAc(btnHayvanlar, new UcHayvanlar(), "Hayvan Kayıt ve Düzenleme İşlemleri");
            btnEgitmenler.Click += (s, e) => SayfaAc(btnEgitmenler, new UcEgitmenler(), "Eğitmen ve İletişim Kayıtları");
            btnGosteriler.Click += (s, e) => SayfaAc(btnGosteriler, new UcGosteriler(), "Gösteri Programı ve Fiyat Yönetimi");
            btnAlanlar.Click += (s, e) => SayfaAc(btnAlanlar, new UcAlanlar(), "Gösteri Alanları ve Kapasite Yönetimi");
            btnPlanlama.Click += (s, e) => SayfaAc(btnPlanlama, new UcPlanlama(), "Gösteri – Hayvan – Eğitmen Eşleştirme");

            pnlSolMenu.Controls.Add(btnPlanlama);
            pnlSolMenu.Controls.Add(btnAlanlar);
            pnlSolMenu.Controls.Add(btnGosteriler);
            pnlSolMenu.Controls.Add(btnEgitmenler);
            pnlSolMenu.Controls.Add(btnHayvanlar);
            pnlSolMenu.Controls.Add(btnDashboard);
            pnlSolMenu.Controls.Add(pnlLogo);

            // Üst Başlık Bandı
            pnlUstBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 65,
                BackColor = Color.White,
                Padding = new Padding(25, 0, 25, 0)
            };
            lblSayfaBaslik = new Label
            {
                Text = "Genel Bakış",
                Font = new Font("Segoe UI", 14F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft
            };
            pnlUstBar.Controls.Add(lblSayfaBaslik);

            // Ana İçerik Alanı
            pnlIcerik = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(241, 245, 249),
                Padding = new Padding(15)
            };

            this.Controls.Add(pnlIcerik);
            this.Controls.Add(pnlUstBar);
            this.Controls.Add(pnlSolMenu);

            // Açılışta Ana Sayfa yüklensin
            SayfaAc(btnDashboard, new UcDashboard(), "Genel Bakış ve Canlı İstatistikler");
        }

        private Button MenuButonuOlustur(string metin)
        {
            Button btn = new Button
            {
                Text = metin,
                Dock = DockStyle.Top,
                Height = 52,
                FlatStyle = FlatStyle.Flat,
                ForeColor = Color.FromArgb(203, 213, 225),
                BackColor = Color.FromArgb(15, 23, 42),
                Font = new Font("Segoe UI", 10.5F, FontStyle.Regular),
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(15, 0, 0, 0),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(30, 41, 59);
            return btn;
        }

        private void SayfaAc(Button tiklananButon, UserControl sayfa, string baslik)
        {
            if (aktifButon != null)
            {
                aktifButon.BackColor = Color.FromArgb(15, 23, 42);
                aktifButon.ForeColor = Color.FromArgb(203, 213, 225);
                aktifButon.Font = new Font("Segoe UI", 10.5F, FontStyle.Regular);
            }

            aktifButon = tiklananButon;
            aktifButon.BackColor = Color.FromArgb(16, 185, 129);
            aktifButon.ForeColor = Color.White;
            aktifButon.Font = new Font("Segoe UI", 10.5F, FontStyle.Bold);

            lblSayfaBaslik.Text = baslik;
            pnlIcerik.Controls.Clear();
            sayfa.Dock = DockStyle.Fill;
            pnlIcerik.Controls.Add(sayfa);
        }

        private UserControl HazirlaniyorSayfasi(string modulAdi)
        {
            UserControl uc = new UserControl { BackColor = Color.FromArgb(241, 245, 249) };
            Label lbl = new Label
            {
                Text = modulAdi + " modülü sıradaki adımda eklenecek.",
                Font = new Font("Segoe UI", 13F, FontStyle.Italic),
                ForeColor = Color.FromArgb(100, 116, 139),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter
            };
            uc.Controls.Add(lbl);
            return uc;
        }
    }
}