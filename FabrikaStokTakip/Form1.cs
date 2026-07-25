using System;
using System.Data;
using System.Data.SQLite;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace FabrikaStokTakip
{
    public partial class Form1 : Form
    {
        private readonly string baglantiYolu = "Data Source=StokTakip.db;Version=3;";

        // CANIAS ERP KURUMSAL RENK PALETİ
        private readonly Color colorCaniasNavy = Color.FromArgb(18, 38, 58);      // #12263A Koyu Kurumsal Lacivert
        private readonly Color colorCaniasBg = Color.FromArgb(242, 245, 248);     // Modern Arka Plan
        private readonly Color colorCardBg = Color.White;                         // Bütünleşik Kart Arka Planı
        private readonly Color colorCaniasButton = Color.FromArgb(41, 98, 153);   // #296299 Canias Buton Mavisi
        private readonly Color colorSuccessGreen = Color.FromArgb(46, 125, 50);   // Yeşil (Ekleme ve Excel için)
        private readonly Color colorDangerRed = Color.FromArgb(198, 40, 40);      // Kırmızı (Çıkarma için)

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private const int DWMWA_CAPTION_COLOR = 35;
        private const int DWMWA_TEXT_COLOR = 36;

        private ListBox lstMalzemeler;
        private TextBox txtMiktar;
        private Label lblSeciliMalzeme, lblBirimGosterge;

        private TextBox txtParcaAdi, txtFirmaAdi, txtMiktarServis, txtAciklama;
        private ComboBox cmbDurum;
        private DataGridView dgvDisServis;
        private int seciliServisId = -1;

        private readonly string[,] malzemeListesi = new string[,] {
            { "Demir Profil", "Metre", "Grup1" }, { "Sac Levha", "Adet", "Grup1" }, { "Sanayi Boyası", "Litre", "Grup1" },
            { "Kaynak Elektrodu", "Paket", "Grup1" }, { "Çelik Vida", "Koli", "Grup1" }, { "Rulman", "Adet", "Grup1" },
            { "Hidrolik Yağ", "Litre", "Grup1" }, { "Zımpara Kağıdı", "Adet", "Grup1" }, { "M8 Somun", "Kilo", "Grup1" },
            { "M10 Civata", "Koli", "Grup1" }, { "Kesici Disk", "Adet", "Grup2" }, { "Eldiven", "Çift", "Grup2" },
            { "Maske", "Kutu", "Grup2" }, { "Temizlik Bezi", "Paket", "Grup2" }, { "WD-40", "Adet", "Grup2" },
            { "Matkap Ucu", "Adet", "Grup2" }, { "Tiner", "Litre", "Grup2" }, { "Fırça", "Adet", "Grup2" },
            { "Üstüpü", "Kilo", "Grup2" }, { "Koli Bandı", "Adet", "Grup2" }, { "Streç Film", "Rulo", "Grup2" },
            { "Yüzey Temizleyici", "Bidon", "Grup2" }, { "İş Ayakkabısı", "Çift", "Grup2" }, { "Gözlük", "Adet", "Grup2" },
            { "Yağ Çözücü", "Litre", "Grup2" }
        };

        public Form1()
        {
            this.Text = "SÖĞÜTSEN - ERP STOK VE DIŞ SERVİS YÖNETİMİ";
            this.Size = new Size(1280, 840);
            this.MinimumSize = new Size(1100, 720);
            this.BackColor = colorCaniasBg;
            this.StartPosition = FormStartPosition.CenterScreen;

            TabControl tabAna = new TabControl()
            {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI Semibold", 10F, FontStyle.Bold),
                Padding = new Point(20, 10)
            };

            TabPage tabStok = new TabPage("📦 STOK YÖNETİMİ (STK01)") { BackColor = colorCaniasBg };
            TabPage tabServis = new TabPage("🛠️ DIŞ SERVİS & TAMİR (SRV01)") { BackColor = colorCaniasBg };

            tabAna.Controls.Add(tabStok);
            tabAna.Controls.Add(tabServis);
            this.Controls.Add(tabAna);

            ArayuzStokOlustur(tabStok);
            ArayuzServisOlustur(tabServis);

            this.Load += (s, e) => {
                PencereBaslikRengiAyarla(this.Handle, colorCaniasNavy, Color.White);
                VeritabaniKurulumu();
                ServisListesiGuncelle();
            };
        }

        public static void PencereBaslikRengiAyarla(IntPtr handle, Color baslikRengi, Color yaziRengi)
        {
            try
            {
                int captionColor = ColorTranslator.ToWin32(baslikRengi);
                DwmSetWindowAttribute(handle, DWMWA_CAPTION_COLOR, ref captionColor, sizeof(int));

                int textColor = ColorTranslator.ToWin32(yaziRengi);
                DwmSetWindowAttribute(handle, DWMWA_TEXT_COLOR, ref textColor, sizeof(int));
            }
            catch { }
        }

        private void VeritabaniKurulumu()
        {
            using (var b = new SQLiteConnection(baglantiYolu))
            {
                b.Open();

                string sqlMalzeme = @"CREATE TABLE IF NOT EXISTS Malzemeler (
                                        ID INTEGER PRIMARY KEY AUTOINCREMENT,
                                        MalzemeAdi TEXT UNIQUE,
                                        MalzemeBirimi TEXT,
                                        Grup TEXT,
                                        Miktar REAL DEFAULT 0,
                                        ToplamKullanilan REAL DEFAULT 0
                                     );";

                string sqlServis = @"CREATE TABLE IF NOT EXISTS DisServis (
                                        ID INTEGER PRIMARY KEY AUTOINCREMENT,
                                        ParcaAdi TEXT,
                                        FirmaAdi TEXT,
                                        Miktar TEXT,
                                        Durum TEXT,
                                        Aciklama TEXT,
                                        Tarih TEXT
                                     );";

                using (var cmd = new SQLiteCommand(sqlMalzeme, b)) cmd.ExecuteNonQuery();
                using (var cmd = new SQLiteCommand(sqlServis, b)) cmd.ExecuteNonQuery();

                // Eksik kolon koruması
                KolonEkleEgerYoksa(b, "Malzemeler", "Miktar", "REAL DEFAULT 0");
                KolonEkleEgerYoksa(b, "Malzemeler", "ToplamKullanilan", "REAL DEFAULT 0");

                for (int i = 0; i < malzemeListesi.GetLength(0); i++)
                {
                    string sqlEkle = @"INSERT INTO Malzemeler (MalzemeAdi, MalzemeBirimi, Grup) 
                                       VALUES (@p1, @p2, @p3) 
                                       ON CONFLICT(MalzemeAdi) DO UPDATE SET 
                                       MalzemeBirimi = excluded.MalzemeBirimi, 
                                       Grup = excluded.Grup;";

                    using (var cmd = new SQLiteCommand(sqlEkle, b))
                    {
                        cmd.Parameters.AddWithValue("@p1", malzemeListesi[i, 0]);
                        cmd.Parameters.AddWithValue("@p2", malzemeListesi[i, 1]);
                        cmd.Parameters.AddWithValue("@p3", malzemeListesi[i, 2]);
                        cmd.ExecuteNonQuery();
                    }
                }
            }
        }

        private void KolonEkleEgerYoksa(SQLiteConnection b, string tabloAdi, string kolonAdi, string kolonTipi)
        {
            try
            {
                string sql = $"ALTER TABLE {tabloAdi} ADD COLUMN {kolonAdi} {kolonTipi};";
                using (var cmd = new SQLiteCommand(sql, b)) { cmd.ExecuteNonQuery(); }
            }
            catch { }
        }

        // DataGridView boşluklarına tıklandığında seçimi ve kilitlenmeyi kaldıran ortak metot
        private void DataGridView_BoslukTiklanti(object sender, MouseEventArgs e)
        {
            DataGridView dgv = sender as DataGridView;
            if (dgv != null)
            {
                DataGridView.HitTestInfo hit = dgv.HitTest(e.X, e.Y);
                if (hit.Type == DataGridViewHitTestType.None)
                {
                    dgv.ClearSelection();
                    dgv.CurrentCell = null;
                }
            }
        }

        #region SEKME 1 - STOK YÖNETİMİ
        private void ArayuzStokOlustur(TabPage page)
        {
            Panel pnlAnaSayfa = new Panel()
            {
                Dock = DockStyle.Fill,
                BackColor = colorCardBg,
                Padding = new Padding(15)
            };

            TableLayoutPanel mainLayout = new TableLayoutPanel()
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1
            };
            mainLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40F));
            mainLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60F));

            // Sol Panel: Malzeme Listesi
            Panel pnlSol = new Panel()
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Padding = new Padding(0, 0, 10, 0)
            };

            Label lblListeBaslik = new Label()
            {
                Text = "MALZEME LİSTESİ",
                Dock = DockStyle.Top,
                Height = 35,
                Font = new Font("Segoe UI Semibold", 11F, FontStyle.Bold),
                ForeColor = colorCaniasNavy
            };

            lstMalzemeler = new ListBox()
            {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 10.5F, FontStyle.Regular),
                BorderStyle = BorderStyle.FixedSingle,
                ItemHeight = 32,
                ForeColor = Color.FromArgb(44, 62, 80)
            };

            for (int i = 0; i < malzemeListesi.GetLength(0); i++)
                lstMalzemeler.Items.Add(malzemeListesi[i, 0]);

            pnlSol.Controls.Add(lstMalzemeler);
            pnlSol.Controls.Add(lblListeBaslik);

            // Sağ Panel Layout
            TableLayoutPanel sagLayout = new TableLayoutPanel()
            {
                Dock = DockStyle.Fill,
                RowCount = 2,
                Padding = new Padding(15, 0, 0, 0)
            };
            sagLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 65F));
            sagLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 35F));

            Panel pnlIslem = new Panel()
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White
            };

            Label lblIslemBaslik = new Label()
            {
                Text = "STOK HAREKET & RAPORLAMA",
                Dock = DockStyle.Top,
                Height = 35,
                Font = new Font("Segoe UI Semibold", 11F, FontStyle.Bold),
                ForeColor = colorCaniasNavy
            };

            Panel pnlFormContainer = new Panel() { Dock = DockStyle.Fill };

            Panel pnlBilgi = new Panel()
            {
                Dock = DockStyle.Top,
                Height = 75,
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(8)
            };
            lblSeciliMalzeme = new Label()
            {
                Text = "Listeden bir malzeme seçiniz",
                Dock = DockStyle.Top,
                Height = 35,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Segoe UI Semibold", 11.5F, FontStyle.Bold),
                ForeColor = colorCaniasButton
            };
            lblBirimGosterge = new Label()
            {
                Text = "Ölçü Birimi: -",
                Dock = DockStyle.Bottom,
                Height = 22,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(120, 144, 156)
            };
            pnlBilgi.Controls.Add(lblSeciliMalzeme);
            pnlBilgi.Controls.Add(lblBirimGosterge);

            Label lblMiktarBaslik = new Label()
            {
                Text = "İşlem Miktarı:",
                Dock = DockStyle.Top,
                Height = 30,
                TextAlign = ContentAlignment.BottomLeft,
                Font = new Font("Segoe UI Semibold", 9.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(71, 85, 105)
            };

            txtMiktar = new TextBox()
            {
                Dock = DockStyle.Top,
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                TextAlign = HorizontalAlignment.Center
            };

            TableLayoutPanel pnlHareketButonlari = new TableLayoutPanel()
            {
                Dock = DockStyle.Top,
                Height = 50,
                ColumnCount = 2,
                Padding = new Padding(0, 8, 0, 0)
            };
            pnlHareketButonlari.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            pnlHareketButonlari.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));

            Button btnEkle = KucukButonTasarim("STOK EKLE (+)", colorSuccessGreen);
            Button btnCikar = KucukButonTasarim("STOK ÇIKAR (-)", colorDangerRed);

            pnlHareketButonlari.Controls.Add(btnEkle, 0, 0);
            pnlHareketButonlari.Controls.Add(btnCikar, 1, 0);

            TableLayoutPanel pnlRaporButonlari = new TableLayoutPanel()
            {
                Dock = DockStyle.Top,
                Height = 45,
                ColumnCount = 2,
                Padding = new Padding(0, 10, 0, 0)
            };
            pnlRaporButonlari.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            pnlRaporButonlari.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));

            Button btnRapor1 = KucukButonTasarim("📋 POLİSAJ RAPORU", colorCaniasButton);
            Button btnRapor2 = KucukButonTasarim("📋 PAKETLEME RAPORU", colorCaniasButton);

            pnlRaporButonlari.Controls.Add(btnRapor1, 0, 0);
            pnlRaporButonlari.Controls.Add(btnRapor2, 1, 0);

            pnlFormContainer.Controls.Add(pnlRaporButonlari);
            pnlFormContainer.Controls.Add(pnlHareketButonlari);
            pnlFormContainer.Controls.Add(txtMiktar);
            pnlFormContainer.Controls.Add(lblMiktarBaslik);
            pnlFormContainer.Controls.Add(pnlBilgi);

            pnlIslem.Controls.Add(pnlFormContainer);
            pnlIslem.Controls.Add(lblIslemBaslik);

            Panel pnlLogoWrapper = new Panel()
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(0, 10, 0, 0)
            };

            PictureBox picLogo = new PictureBox()
            {
                Dock = DockStyle.Right,
                Width = 200,
                SizeMode = PictureBoxSizeMode.Zoom
            };
            picLogo.Image = SogutsenGercekLogoYukle();
            pnlLogoWrapper.Controls.Add(picLogo);

            sagLayout.Controls.Add(pnlIslem, 0, 0);
            sagLayout.Controls.Add(pnlLogoWrapper, 0, 1);

            mainLayout.Controls.Add(pnlSol, 0, 0);
            mainLayout.Controls.Add(sagLayout, 1, 0);

            pnlAnaSayfa.Controls.Add(mainLayout);
            page.Controls.Add(pnlAnaSayfa);

            // Listeden seçim kalktığında arayüzü sıfırlama
            page.Click += (s, e) => { lstMalzemeler.ClearSelected(); lblSeciliMalzeme.Text = "Listeden bir malzeme seçiniz"; lblBirimGosterge.Text = "Ölçü Birimi: -"; };

            lstMalzemeler.SelectedIndexChanged += (s, e) => {
                if (lstMalzemeler.SelectedIndex != -1)
                {
                    lblSeciliMalzeme.Text = lstMalzemeler.SelectedItem.ToString();
                    lblBirimGosterge.Text = "Ölçü Birimi: " + malzemeListesi[lstMalzemeler.SelectedIndex, 1].ToUpper();
                }
            };

            btnEkle.Click += (s, e) => StokGuncelle(true);
            btnCikar.Click += (s, e) => StokGuncelle(false);
            btnRapor1.Click += (s, e) => new FormRapor(baglantiYolu, "Grup1", "POLİSAJ SAYIM RAPORU", colorCaniasNavy, colorCaniasButton, colorSuccessGreen).ShowDialog();
            btnRapor2.Click += (s, e) => new FormRapor(baglantiYolu, "Grup2", "PAKETLEME SAYIM RAPORU", colorCaniasNavy, colorCaniasButton, colorSuccessGreen).ShowDialog();
        }

        private Image SogutsenGercekLogoYukle()
        {
            string logoYolu = Path.Combine(Application.StartupPath, "sogutsen_logo.png");

            if (File.Exists(logoYolu))
            {
                try
                {
                    using (var stream = new FileStream(logoYolu, FileMode.Open, FileAccess.Read))
                    {
                        return Image.FromStream(stream);
                    }
                }
                catch { }
            }

            Bitmap bmp = new Bitmap(200, 200);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.FromArgb(204, 0, 0));

                using (Font fontBaslik = new Font("Segoe UI", 11, FontStyle.Bold))
                using (Brush brushBeyaz = new SolidBrush(Color.White))
                {
                    StringFormat sf = new StringFormat() { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
                    g.DrawString("söğütsen\nseramik", fontBaslik, brushBeyaz, new RectangleF(0, 0, 200, 200), sf);
                }
            }
            return bmp;
        }

        private void StokGuncelle(bool eklemeMi)
        {
            if (lstMalzemeler.SelectedIndex == -1)
            {
                MessageBox.Show("Lütfen listeden bir malzeme seçin!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (!double.TryParse(txtMiktar.Text.Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out double miktar) || miktar <= 0)
            {
                MessageBox.Show("Lütfen geçerli pozitif bir miktar girin!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string seciliMalzeme = lstMalzemeler.SelectedItem.ToString();

            using (var b = new SQLiteConnection(baglantiYolu))
            {
                b.Open();
                string sql = eklemeMi
                    ? "UPDATE Malzemeler SET Miktar = Miktar + @m WHERE MalzemeAdi = @p"
                    : "UPDATE Malzemeler SET Miktar = Miktar - @m, ToplamKullanilan = ToplamKullanilan + @m WHERE MalzemeAdi = @p";

                using (var cmd = new SQLiteCommand(sql, b))
                {
                    cmd.Parameters.AddWithValue("@m", miktar);
                    cmd.Parameters.AddWithValue("@p", seciliMalzeme);
                    cmd.ExecuteNonQuery();
                }
            }

            txtMiktar.Clear();
            MessageBox.Show($"Stok hareketi başarıyla işlendi: {(eklemeMi ? "+" : "-")}{miktar}", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        #endregion

        #region SEKME 2 - DIŞ SERVİS & TAMİR TAKİBİ
        private void ArayuzServisOlustur(TabPage page)
        {
            Panel pnlAnaServis = new Panel()
            {
                Dock = DockStyle.Fill,
                BackColor = colorCardBg,
                Padding = new Padding(15)
            };

            TableLayoutPanel mainLayout = new TableLayoutPanel() { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 160F));
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Panel pnlForm = new Panel() { Dock = DockStyle.Fill, BackColor = Color.White };

            Label lblServisFormBaslik = new Label()
            {
                Text = "YENİ SERVİS / TAMİR KAYDI",
                Dock = DockStyle.Top,
                Height = 28,
                Font = new Font("Segoe UI Semibold", 11F, FontStyle.Bold),
                ForeColor = colorCaniasNavy
            };

            TableLayoutPanel formLayout = new TableLayoutPanel() { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 3, Padding = new Padding(0, 5, 0, 0) };
            formLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            formLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            formLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            formLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));

            txtParcaAdi = new TextBox() { Dock = DockStyle.Top, Font = new Font("Segoe UI", 10F) };
            txtFirmaAdi = new TextBox() { Dock = DockStyle.Top, Font = new Font("Segoe UI", 10F) };
            txtMiktarServis = new TextBox() { Dock = DockStyle.Top, Font = new Font("Segoe UI", 10F) };

            cmbDurum = new ComboBox() { Dock = DockStyle.Top, Font = new Font("Segoe UI", 10F), DropDownStyle = ComboBoxStyle.DropDownList };
            cmbDurum.Items.AddRange(new string[] { "Gönderilmedi", "Gönderildi / Bekliyor", "Teslim Alındı" });
            cmbDurum.SelectedIndex = 1;

            txtAciklama = new TextBox() { Dock = DockStyle.Top, Font = new Font("Segoe UI", 10F) };

            Button btnKaydet = KucukButonTasarim("KAYDET / EKLE", colorCaniasButton);
            Button btnDurumGuncelle = KucukButonTasarim("DURUM GÜNCELLE", colorCaniasButton);

            formLayout.Controls.Add(new Label() { Text = "Parça Adı:", AutoSize = true, Font = new Font("Segoe UI Semibold", 9F) }, 0, 0);
            formLayout.Controls.Add(txtParcaAdi, 0, 1);

            formLayout.Controls.Add(new Label() { Text = "Gönderilen Firma / Servis:", AutoSize = true, Font = new Font("Segoe UI Semibold", 9F) }, 1, 0);
            formLayout.Controls.Add(txtFirmaAdi, 1, 1);

            formLayout.Controls.Add(new Label() { Text = "Miktar / Adet:", AutoSize = true, Font = new Font("Segoe UI Semibold", 9F) }, 2, 0);
            formLayout.Controls.Add(txtMiktarServis, 2, 1);

            formLayout.Controls.Add(new Label() { Text = "Durum:", AutoSize = true, Font = new Font("Segoe UI Semibold", 9F) }, 3, 0);
            formLayout.Controls.Add(cmbDurum, 3, 1);

            formLayout.Controls.Add(new Label() { Text = "Açıklama / Arıza Sebebi:", AutoSize = true, Font = new Font("Segoe UI Semibold", 9F) }, 0, 2);
            formLayout.Controls.Add(txtAciklama, 1, 2);
            formLayout.SetColumnSpan(txtAciklama, 2);

            TableLayoutPanel pnlButonlar = new TableLayoutPanel() { Dock = DockStyle.Fill, ColumnCount = 2 };
            pnlButonlar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            pnlButonlar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            pnlButonlar.Controls.Add(btnKaydet, 0, 0);
            pnlButonlar.Controls.Add(btnDurumGuncelle, 1, 0);

            formLayout.Controls.Add(pnlButonlar, 3, 2);

            pnlForm.Controls.Add(formLayout);
            pnlForm.Controls.Add(lblServisFormBaslik);

            Panel pnlListe = new Panel()
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Padding = new Padding(0, 10, 0, 0)
            };

            Label lblServisListeBaslik = new Label()
            {
                Text = "DIŞ SERVİS HAREKET LİSTESİ",
                Dock = DockStyle.Top,
                Height = 30,
                Font = new Font("Segoe UI Semibold", 11F, FontStyle.Bold),
                ForeColor = colorCaniasNavy
            };

            TableLayoutPanel pnlExcelHeader = new TableLayoutPanel()
            {
                Dock = DockStyle.Top,
                Height = 38,
                ColumnCount = 2
            };
            pnlExcelHeader.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 75F));
            pnlExcelHeader.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));

            Button btnServisExcel = KucukButonTasarim("📊 EXCEL'E AKTAR", colorSuccessGreen);
            pnlExcelHeader.Controls.Add(new Label(), 0, 0);
            pnlExcelHeader.Controls.Add(btnServisExcel, 1, 0);

            dgvDisServis = new DataGridView()
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                AllowUserToAddRows = false,
                ReadOnly = true,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                EnableHeadersVisualStyles = false,
                RowTemplate = { Height = 32 },
                Font = new Font("Segoe UI", 9.5F),
                BorderStyle = BorderStyle.FixedSingle
            };
            dgvDisServis.ColumnHeadersHeight = 35;
            dgvDisServis.ColumnHeadersDefaultCellStyle.BackColor = colorCaniasNavy;
            dgvDisServis.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvDisServis.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI Semibold", 9.5F, FontStyle.Bold);

            // Boşluk tıklama entegrasyonu
            dgvDisServis.MouseDown += DataGridView_BoslukTiklanti;

            Panel pnlGridWrap = new Panel() { Dock = DockStyle.Fill };
            pnlGridWrap.Controls.Add(dgvDisServis);

            pnlListe.Controls.Add(pnlGridWrap);
            pnlListe.Controls.Add(pnlExcelHeader);
            pnlListe.Controls.Add(lblServisListeBaslik);

            mainLayout.Controls.Add(pnlForm, 0, 0);
            mainLayout.Controls.Add(pnlListe, 0, 1);
            pnlAnaServis.Controls.Add(mainLayout);
            page.Controls.Add(pnlAnaServis);

            btnKaydet.Click += (s, e) => ServisKaydet();
            btnDurumGuncelle.Click += (s, e) => ServisDurumGuncelle();
            btnServisExcel.Click += (s, e) => DataGridViewExcelAktar(dgvDisServis, "Dis_Servis_Raporu");

            dgvDisServis.SelectionChanged += (s, e) => {
                if (dgvDisServis.SelectedRows.Count > 0)
                {
                    seciliServisId = Convert.ToInt32(dgvDisServis.SelectedRows[0].Cells["ID"].Value);
                    txtParcaAdi.Text = dgvDisServis.SelectedRows[0].Cells["Parça Adı"].Value.ToString();
                    txtFirmaAdi.Text = dgvDisServis.SelectedRows[0].Cells["Firma"].Value.ToString();
                    txtMiktarServis.Text = dgvDisServis.SelectedRows[0].Cells["Miktar"].Value.ToString();
                    cmbDurum.Text = dgvDisServis.SelectedRows[0].Cells["Durum"].Value.ToString();
                    txtAciklama.Text = dgvDisServis.SelectedRows[0].Cells["Açıklama"].Value.ToString();
                }
            };

            page.Click += (s, e) => ServisFormTemizle();
            mainLayout.Click += (s, e) => ServisFormTemizle();
        }

        private void ServisKaydet()
        {
            if (string.IsNullOrWhiteSpace(txtParcaAdi.Text) || string.IsNullOrWhiteSpace(txtFirmaAdi.Text))
            {
                MessageBox.Show("Lütfen Parça Adı ve Firma alanlarını doldurun!", "Eksik Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using (var b = new SQLiteConnection(baglantiYolu))
            {
                b.Open();
                string sql = "INSERT INTO DisServis (ParcaAdi, FirmaAdi, Miktar, Durum, Aciklama, Tarih) VALUES (@p, @f, @m, @d, @a, @t)";
                using (var cmd = new SQLiteCommand(sql, b))
                {
                    cmd.Parameters.AddWithValue("@p", txtParcaAdi.Text);
                    cmd.Parameters.AddWithValue("@f", txtFirmaAdi.Text);
                    cmd.Parameters.AddWithValue("@m", txtMiktarServis.Text);
                    cmd.Parameters.AddWithValue("@d", cmbDurum.Text);
                    cmd.Parameters.AddWithValue("@a", txtAciklama.Text);
                    cmd.Parameters.AddWithValue("@t", DateTime.Now.ToString("dd.MM.yyyy HH:mm"));
                    cmd.ExecuteNonQuery();
                }
            }

            ServisListesiGuncelle();
            ServisFormTemizle();
            MessageBox.Show("Servis kaydı başarıyla oluşturuldu.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void ServisDurumGuncelle()
        {
            if (seciliServisId == -1)
            {
                MessageBox.Show("Lütfen tablodan güncellenecek kaydı seçin!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using (var b = new SQLiteConnection(baglantiYolu))
            {
                b.Open();
                string sql = "UPDATE DisServis SET Durum = @d, Aciklama = @a WHERE ID = @id";
                using (var cmd = new SQLiteCommand(sql, b))
                {
                    cmd.Parameters.AddWithValue("@d", cmbDurum.Text);
                    cmd.Parameters.AddWithValue("@a", txtAciklama.Text);
                    cmd.Parameters.AddWithValue("@id", seciliServisId);
                    cmd.ExecuteNonQuery();
                }
            }

            ServisListesiGuncelle();
            ServisFormTemizle();
            MessageBox.Show("Kayıt durumu güncellendi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void ServisListesiGuncelle()
        {
            using (var b = new SQLiteConnection(baglantiYolu))
            {
                b.Open();
                using (var da = new SQLiteDataAdapter("SELECT ID, ParcaAdi AS [Parça Adı], FirmaAdi AS [Firma], Miktar AS [Miktar], Durum AS [Durum], Tarih AS [Gönderim Tarihi], Aciklama AS [Açıklama] FROM DisServis ORDER BY ID DESC", b))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    dgvDisServis.DataSource = dt;
                }
            }

            foreach (DataGridViewRow row in dgvDisServis.Rows)
            {
                string durum = row.Cells["Durum"].Value?.ToString();
                if (durum == "Teslim Alındı")
                    row.DefaultCellStyle.BackColor = Color.FromArgb(220, 252, 231);
                else if (durum == "Gönderildi / Bekliyor")
                    row.DefaultCellStyle.BackColor = Color.FromArgb(254, 249, 195);
                else if (durum == "Gönderilmedi")
                    row.DefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
            }
        }

        private void ServisFormTemizle()
        {
            seciliServisId = -1;
            dgvDisServis.ClearSelection();
            txtParcaAdi.Clear();
            txtFirmaAdi.Clear();
            txtMiktarServis.Clear();
            txtAciklama.Clear();
            cmbDurum.SelectedIndex = 1;
        }
        #endregion

        #region YARDIMCI METOTLAR VE EXCEL AKTARIM
        private Button KucukButonTasarim(string metin, Color renk)
        {
            Button btn = new Button()
            {
                Text = metin,
                Dock = DockStyle.Fill,
                BackColor = renk,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI Semibold", 9.5F, FontStyle.Bold),
                Margin = new Padding(3),
                Cursor = Cursors.Hand,
                Height = 36
            };
            btn.FlatAppearance.BorderSize = 0;
            return btn;
        }

        public static void DataGridViewExcelAktar(DataGridView dgv, string varsayilanDosyaAdi)
        {
            if (dgv.Rows.Count == 0)
            {
                MessageBox.Show("Dışa aktarılacak veri bulunamadı!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using (SaveFileDialog sfd = new SaveFileDialog()
            {
                Filter = "CSV Dosyası (*.csv)|*.csv",
                FileName = $"{varsayilanDosyaAdi}_{DateTime.Now:yyyyMMdd_HHmmss}.csv"
            })
            {
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        StringBuilder sb = new StringBuilder();

                        for (int i = 0; i < dgv.Columns.Count; i++)
                        {
                            sb.Append(dgv.Columns[i].HeaderText);
                            if (i < dgv.Columns.Count - 1) sb.Append(";");
                        }
                        sb.AppendLine();

                        foreach (DataGridViewRow row in dgv.Rows)
                        {
                            for (int i = 0; i < dgv.Columns.Count; i++)
                            {
                                string hucre = row.Cells[i].Value?.ToString() ?? "";
                                sb.Append(hucre.Replace(";", ","));
                                if (i < dgv.Columns.Count - 1) sb.Append(";");
                            }
                            sb.AppendLine();
                        }

                        File.WriteAllText(sfd.FileName, sb.ToString(), Encoding.UTF8);
                        MessageBox.Show("Veriler başarıyla dışa aktarıldı.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Aktarım sırasında hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }
        #endregion
    }

    #region YARDIMCI RAPOR FORMU
    public class FormRapor : Form
    {
        private readonly string baglantiYolu;
        private readonly string grup;
        private DataGridView dgvRapor;

        public FormRapor(string dbYolu, string grupKodu, string baslik, Color navyColor, Color buttonColor, Color greenColor)
        {
            this.baglantiYolu = dbYolu;
            this.grup = grupKodu;

            this.Text = baslik;
            this.Size = new Size(800, 600);
            this.StartPosition = FormStartPosition.CenterParent;
            this.BackColor = Color.FromArgb(242, 245, 248);

            Form1.PencereBaslikRengiAyarla(this.Handle, navyColor, Color.White);

            TableLayoutPanel mainLayout = new TableLayoutPanel()
            {
                Dock = DockStyle.Fill,
                RowCount = 2,
                Padding = new Padding(12)
            };
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 50F));

            dgvRapor = new DataGridView()
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                AllowUserToAddRows = false,
                ReadOnly = true,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                EnableHeadersVisualStyles = false,
                RowTemplate = { Height = 30 },
                Font = new Font("Segoe UI", 9.5F),
                BorderStyle = BorderStyle.None
            };
            dgvRapor.ColumnHeadersHeight = 35;
            dgvRapor.ColumnHeadersDefaultCellStyle.BackColor = buttonColor;
            dgvRapor.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvRapor.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI Semibold", 9.5F, FontStyle.Bold);

            // Rapor pencerelerinde de boşluğa tıklanınca seçimi sıfırlama
            dgvRapor.MouseDown += (s, e) => {
                DataGridView.HitTestInfo hit = dgvRapor.HitTest(e.X, e.Y);
                if (hit.Type == DataGridViewHitTestType.None)
                {
                    dgvRapor.ClearSelection();
                    dgvRapor.CurrentCell = null;
                }
            };

            Button btnExcel = new Button()
            {
                Text = "📊 EXCEL'E AKTAR",
                Dock = DockStyle.Right,
                Width = 160,
                BackColor = greenColor,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI Semibold", 9.5F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnExcel.FlatAppearance.BorderSize = 0;
            btnExcel.Click += (s, e) => Form1.DataGridViewExcelAktar(dgvRapor, $"{grup}_Sayim_Raporu");

            mainLayout.Controls.Add(dgvRapor, 0, 0);
            mainLayout.Controls.Add(btnExcel, 0, 1);

            this.Controls.Add(mainLayout);
            this.Load += (s, e) => RaporYukle();
        }

        private void RaporYukle()
        {
            using (var b = new SQLiteConnection(baglantiYolu))
            {
                b.Open();
                string sql = "SELECT MalzemeAdi AS [MALZEME ADI], Miktar AS [MEVCUT STOK], MalzemeBirimi AS [BİRİM] FROM Malzemeler WHERE Grup = @g ORDER BY MalzemeAdi ASC";
                using (var da = new SQLiteDataAdapter(sql, b))
                {
                    da.SelectCommand.Parameters.AddWithValue("@g", grup);
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    dgvRapor.DataSource = dt;
                }
            }
        }
    }
    #endregion
}