using System;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace ZooManagementApp.DataAccess
{
    public static class CsvExporter
    {
        public static void DataGridViewToCsv(DataGridView dgv, string varsayilanDosyaAdi)
        {
            if (dgv == null || dgv.Rows.Count == 0)
            {
                MessageBox.Show("Dışa aktarılacak kayıt bulunamadı.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Filter = "Excel CSV Dosyası (*.csv)|*.csv";
                sfd.FileName = $"{varsayilanDosyaAdi}_{DateTime.Now:yyyyMMdd_HHmm}.csv";
                sfd.Title = "Raporu Kaydet";

                if (sfd.ShowDialog() != DialogResult.OK) return;

                try
                {
                    StringBuilder sb = new StringBuilder();

                    // Görünür sütun başlıklarını yaz (Türkiye Excel standardı için noktalı virgül ;)
                    bool ilkSutun = true;
                    foreach (DataGridViewColumn col in dgv.Columns)
                    {
                        if (!col.Visible) continue;
                        if (!ilkSutun) sb.Append(";");
                        sb.Append(CsvKacis(col.HeaderText));
                        ilkSutun = false;
                    }
                    sb.AppendLine();

                    // Satır verilerini yaz
                    foreach (DataGridViewRow row in dgv.Rows)
                    {
                        if (row.IsNewRow) continue;
                        ilkSutun = true;
                        foreach (DataGridViewColumn col in dgv.Columns)
                        {
                            if (!col.Visible) continue;
                            if (!ilkSutun) sb.Append(";");
                            string deger = row.Cells[col.Index].FormattedValue?.ToString() ?? "";
                            sb.Append(CsvKacis(deger));
                            ilkSutun = false;
                        }
                        sb.AppendLine();
                    }

                    // UTF-8 BOM ile kaydet ki Excel'de Türkçe karakterler (ş, ğ, ü, ö, ç, İ) bozulmasın
                    File.WriteAllText(sfd.FileName, sb.ToString(), new UTF8Encoding(true));

                    if (MessageBox.Show("Rapor başarıyla kaydedildi. Şimdi Excel ile açmak ister misiniz?",
                        "Dışa Aktarma Tamamlandı", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    {
                        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                        {
                            FileName = sfd.FileName,
                            UseShellExecute = true
                        });
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Dosya kaydedilirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private static string CsvKacis(string metin)
        {
            if (metin.Contains(";") || metin.Contains("\"") || metin.Contains("\n"))
                return "\"" + metin.Replace("\"", "\"\"") + "\"";
            return metin;
        }
    }
}