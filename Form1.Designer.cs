namespace ZooManagementApp
{
    partial class Form1
    {
        private System.ComponentModel.IContainer components = null;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        private void InitializeComponent()
        {
            this.dgvHayvanlar = new System.Windows.Forms.DataGridView();
            this.txtHayvanKod = new System.Windows.Forms.TextBox();
            this.txtAd = new System.Windows.Forms.TextBox();
            this.txtIrk = new System.Windows.Forms.TextBox();
            this.txtCinsiyet = new System.Windows.Forms.TextBox();
            this.txtYas = new System.Windows.Forms.TextBox();
            this.txtKimlikNo = new System.Windows.Forms.TextBox();
            this.btnListele = new System.Windows.Forms.Button();
            this.btnEkle = new System.Windows.Forms.Button();
            this.btnGuncelle = new System.Windows.Forms.Button();
            this.btnSil = new System.Windows.Forms.Button();
            this.lbl1 = new System.Windows.Forms.Label();
            this.lbl2 = new System.Windows.Forms.Label();
            this.lbl3 = new System.Windows.Forms.Label();
            this.lbl4 = new System.Windows.Forms.Label();
            this.lbl5 = new System.Windows.Forms.Label();
            this.lbl6 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.dgvHayvanlar)).BeginInit();
            this.SuspendLayout();

            this.dgvHayvanlar.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvHayvanlar.Location = new System.Drawing.Point(250, 20);
            this.dgvHayvanlar.Name = "dgvHayvanlar";
            this.dgvHayvanlar.Size = new System.Drawing.Size(520, 320);

            this.lbl1.Text = "Hayvan Kodu:"; this.lbl1.Location = new System.Drawing.Point(20, 23); this.lbl1.AutoSize = true;
            this.txtHayvanKod.Location = new System.Drawing.Point(110, 20); this.txtHayvanKod.Size = new System.Drawing.Size(120, 22);

            this.lbl2.Text = "Ad:"; this.lbl2.Location = new System.Drawing.Point(20, 58); this.lbl2.AutoSize = true;
            this.txtAd.Location = new System.Drawing.Point(110, 55); this.txtAd.Size = new System.Drawing.Size(120, 22);

            this.lbl3.Text = "Irk:"; this.lbl3.Location = new System.Drawing.Point(20, 93); this.lbl3.AutoSize = true;
            this.txtIrk.Location = new System.Drawing.Point(110, 90); this.txtIrk.Size = new System.Drawing.Size(120, 22);

            this.lbl4.Text = "Cinsiyet:"; this.lbl4.Location = new System.Drawing.Point(20, 128); this.lbl4.AutoSize = true;
            this.txtCinsiyet.Location = new System.Drawing.Point(110, 125); this.txtCinsiyet.Size = new System.Drawing.Size(120, 22);

            this.lbl5.Text = "Yaş:"; this.lbl5.Location = new System.Drawing.Point(20, 163); this.lbl5.AutoSize = true;
            this.txtYas.Location = new System.Drawing.Point(110, 160); this.txtYas.Size = new System.Drawing.Size(120, 22);

            this.lbl6.Text = "Eğitmen TC:"; this.lbl6.Location = new System.Drawing.Point(20, 198); this.lbl6.AutoSize = true;
            this.txtKimlikNo.Location = new System.Drawing.Point(110, 195); this.txtKimlikNo.Size = new System.Drawing.Size(120, 22);

            this.btnListele.Text = "Listele"; this.btnListele.Location = new System.Drawing.Point(20, 240); this.btnListele.Size = new System.Drawing.Size(95, 35);
        

            this.btnEkle.Text = "Ekle"; this.btnEkle.Location = new System.Drawing.Point(135, 240); this.btnEkle.Size = new System.Drawing.Size(95, 35);
            

            this.btnGuncelle.Text = "Güncelle"; this.btnGuncelle.Location = new System.Drawing.Point(20, 290); this.btnGuncelle.Size = new System.Drawing.Size(95, 35);
         
            this.btnSil.Text = "Sil"; this.btnSil.Location = new System.Drawing.Point(135, 290); this.btnSil.Size = new System.Drawing.Size(95, 35);
            

            this.ClientSize = new System.Drawing.Size(800, 370);
            this.Controls.AddRange(new System.Windows.Forms.Control[] {
                this.dgvHayvanlar, this.lbl1, this.txtHayvanKod, this.lbl2, this.txtAd,
                this.lbl3, this.txtIrk, this.lbl4, this.txtCinsiyet, this.lbl5, this.txtYas,
                this.lbl6, this.txtKimlikNo, this.btnListele, this.btnEkle, this.btnGuncelle, this.btnSil
            });
            this.Name = "Form1";
            this.Text = "Hayvanat Bahçesi Yönetim Sistemi";
            
            ((System.ComponentModel.ISupportInitialize)(this.dgvHayvanlar)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        private System.Windows.Forms.DataGridView dgvHayvanlar;
        private System.Windows.Forms.TextBox txtHayvanKod, txtAd, txtIrk, txtCinsiyet, txtYas, txtKimlikNo;
        private System.Windows.Forms.Button btnListele, btnEkle, btnGuncelle, btnSil;
        private System.Windows.Forms.Label lbl1, lbl2, lbl3, lbl4, lbl5, lbl6;
    }
}