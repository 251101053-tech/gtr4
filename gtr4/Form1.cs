using System;
using System.Data;
using System.Data.SQLite;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using System.IO;
using System.Media;
using System.Text;
using System.Windows.Forms;
using MaterialSkin;
using MaterialSkin.Controls;

namespace gtr4
{
    public partial class Form1 : MaterialForm
    {
        string dbYolu = "Data Source=obs.db;Version=3;";
        int seciliOgrId = 0;
        int seciliDersId = 0;
        string aktifDil = "TR";
        bool koyuTema = false;
        int renkIndex = 0;

        DataTable dtOgrencilerCache = new DataTable();
        DataTable dtDerslerCache = new DataTable();
        DataTable dtSinavTakvimi = new DataTable();

        // Üst ve Alt Bar
        MaterialButton btnDilTR, btnDilEN;
        Label lblIstatistik, lblSaat;
        Timer tmrSaat;

        // 7 Temiz Sekme
        MaterialTabSelector tabSelector;
        MaterialTabControl tabControl;
        TabPage tabOzet, tabOgrenci, tabDers, tabKayit, tabSinav, tabDokum, tabAyarlar;

        // 1. Sekme: Genel Bakış
        Panel pnlGrafik;
        Label lblKartOgr, lblKartDers, lblKartKayit, lblKartOrtKredi;

        // 2. Sekme: Öğrenci
        MaterialTextBox2 txtOgrAra, txtOgrNo, txtOgrAd, txtOgrBolum;
        MaterialButton btnOgrEkle, btnOgrGuncelle, btnOgrSil;
        DataGridView dgvOgrenciler;

        // 3. Sekme: Ders
        MaterialTextBox2 txtDersAra, txtDersKodu, txtDersAdi, txtDersKredi;
        MaterialButton btnDersEkle, btnDersGuncelle, btnDersSil;
        DataGridView dgvDersler;

        // 4. Sekme: Kayıt
        MaterialComboBox cmbKayitOgrenci, cmbKayitDers;
        MaterialButton btnDersKaydet, btnKayitSil;
        DataGridView dgvKayitlar;

        // 5. Sekme: Otomatik Sınav Takvimi
        MaterialComboBox cmbSinavTuru;
        MaterialButton btnSinavOlustur, btnSinavYazdir;
        DataGridView dgvSinavlar;

        // 6. Sekme: Dökümler
        MaterialComboBox cmbDokumTuru, cmbDokumOgrenciSec;
        MaterialButton btnDokumAl, btnYazdir, btnExcelAktar, btnTranskript;
        DataGridView dgvDokum;

        // 7. Sekme: Kimlik Kartı & Ayarlar
        MaterialCard cardKimlik, cardGorunum, cardVeri;
        Label lblBaslikKimlik, lblBaslikGorunum, lblBaslikVeri;
        MaterialComboBox cmbKartOgrenciSec;
        MaterialButton btnKimlikKart, btnTema, btnRenk, btnDemoVeri, btnYedekAl, btnTemizle;

        PrintDocument printDocument;
        PrintDocument kimlikDocument;
        PrintDocument transkriptDocument;
        PrintDocument sinavDocument;
        PrintPreviewDialog printPreviewDialog;
        int yazdirilanSatirIndex = 0;

        private void Form1_Load(object sender, EventArgs e)
        {

        }

        public Form1()
        {
            InitializeComponent();
            ArayuzuOlustur();
            VeritabaniOlustur();
            DiliUygula("TR");
            TumVerileriYenile();
        }

        private void ArayuzuOlustur()
        {
            this.Controls.Clear();
            this.Size = new Size(1080, 730);
            this.StartPosition = FormStartPosition.CenterScreen;

            var skinManager = MaterialSkinManager.Instance;
            skinManager.AddFormToManage(this);
            skinManager.Theme = MaterialSkinManager.Themes.LIGHT;
            skinManager.ColorScheme = new ColorScheme(
                Primary.Indigo600, Primary.Indigo800,
                Primary.Indigo200, Accent.Pink200,
                TextShade.WHITE
            );

            // SADE ÜST BAR
            Panel pnlUst = new Panel
            {
                Dock = DockStyle.Top,
                Height = 44,
                BackColor = Color.FromArgb(48, 63, 159)
            };

            lblSaat = new Label
            {
                Location = new Point(20, 5),
                Size = new Size(260, 34),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft
            };

            btnDilTR = new MaterialButton { Text = "TÜRKÇE", Location = new Point(845, 4), Width = 95, Type = MaterialButton.MaterialButtonType.Contained };
            btnDilEN = new MaterialButton { Text = "ENGLISH", Location = new Point(950, 4), Width = 95, Type = MaterialButton.MaterialButtonType.Contained };

            btnDilTR.Click += (s, e) => DiliUygula("TR");
            btnDilEN.Click += (s, e) => DiliUygula("EN");

            pnlUst.Controls.AddRange(new Control[] { lblSaat, btnDilTR, btnDilEN });

            tmrSaat = new Timer { Interval = 1000 };
            tmrSaat.Tick += (s, e) => { lblSaat.Text = "🕒 " + DateTime.Now.ToString("dd.MM.yyyy  HH:mm:ss"); };
            tmrSaat.Start();
            lblSaat.Text = "🕒 " + DateTime.Now.ToString("dd.MM.yyyy  HH:mm:ss");

            // ALT CANLI İSTATİSTİK BARI
            Panel pnlAlt = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 36,
                BackColor = Color.FromArgb(48, 63, 159)
            };

            lblIstatistik = new Label
            {
                Dock = DockStyle.Fill,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleCenter
            };
            pnlAlt.Controls.Add(lblIstatistik);

            // 7 TEMİZ SEKME
            tabControl = new MaterialTabControl { Dock = DockStyle.Fill };
            tabOzet = new TabPage();
            tabOgrenci = new TabPage();
            tabDers = new TabPage();
            tabKayit = new TabPage();
            tabSinav = new TabPage();
            tabDokum = new TabPage();
            tabAyarlar = new TabPage();

            tabControl.TabPages.AddRange(new[] { tabOzet, tabOgrenci, tabDers, tabKayit, tabSinav, tabDokum, tabAyarlar });

            tabSelector = new MaterialTabSelector
            {
                BaseTabControl = tabControl,
                Dock = DockStyle.Top,
                Height = 48
            };

            this.Controls.Add(tabControl);
            this.Controls.Add(tabSelector);
            this.Controls.Add(pnlUst);
            this.Controls.Add(pnlAlt);

            // =========================================================
            // 1. SAYFA: GENEL BAKIŞ (DASHBOARD & CANLI GRAFİK)
            // =========================================================
            lblKartOgr = KartOlustur(new Point(25, 25), Color.FromArgb(63, 81, 181));
            lblKartDers = KartOlustur(new Point(280, 25), Color.FromArgb(0, 150, 136));
            lblKartKayit = KartOlustur(new Point(535, 25), Color.FromArgb(233, 30, 99));
            lblKartOrtKredi = KartOlustur(new Point(790, 25), Color.FromArgb(255, 152, 0));

            pnlGrafik = new Panel
            {
                Location = new Point(25, 155),
                Size = new Size(1005, 355),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };
            pnlGrafik.Paint += PnlGrafik_Paint;

            tabOzet.Controls.AddRange(new Control[] { lblKartOgr, lblKartDers, lblKartKayit, lblKartOrtKredi, pnlGrafik });

            // =========================================================
            // 2. SAYFA: ÖĞRENCİ İŞLEMLERİ
            // =========================================================
            txtOgrNo = new MaterialTextBox2 { Location = new Point(25, 25), Width = 260 };
            txtOgrAd = new MaterialTextBox2 { Location = new Point(25, 95), Width = 260 };
            txtOgrBolum = new MaterialTextBox2 { Location = new Point(25, 165), Width = 260 };

            btnOgrEkle = new MaterialButton { Location = new Point(25, 240), Width = 82 };
            btnOgrGuncelle = new MaterialButton { Location = new Point(113, 240), Width = 92 };
            btnOgrSil = new MaterialButton { Location = new Point(211, 240), Width = 74 };

            txtOgrAra = new MaterialTextBox2 { Location = new Point(315, 25), Width = 715 };
            txtOgrAra.TextChanged += (s, e) =>
            {
                if (dtOgrencilerCache != null)
                {
                    string aranan = txtOgrAra.Text.Replace("'", "''");
                    dtOgrencilerCache.DefaultView.RowFilter = $"OgrenciNo LIKE '%{aranan}%' OR AdSoyad LIKE '%{aranan}%' OR Bolum LIKE '%{aranan}%'";
                }
            };

            dgvOgrenciler = TabloStiliOlustur(new Point(315, 90), new Size(715, 420));

            btnOgrEkle.Click += BtnOgrEkle_Click;
            btnOgrGuncelle.Click += BtnOgrGuncelle_Click;
            btnOgrSil.Click += BtnOgrSil_Click;
            dgvOgrenciler.CellClick += (s, e) =>
            {
                if (e.RowIndex >= 0)
                {
                    var row = dgvOgrenciler.Rows[e.RowIndex];
                    seciliOgrId = Convert.ToInt32(row.Cells["Id"].Value);
                    txtOgrNo.Text = row.Cells["OgrenciNo"].Value.ToString();
                    txtOgrAd.Text = row.Cells["AdSoyad"].Value.ToString();
                    txtOgrBolum.Text = row.Cells["Bolum"].Value.ToString();
                }
            };
            dgvOgrenciler.CellDoubleClick += TabloHucreKopyala;

            tabOgrenci.Controls.AddRange(new Control[] { txtOgrAra, txtOgrNo, txtOgrAd, txtOgrBolum, btnOgrEkle, btnOgrGuncelle, btnOgrSil, dgvOgrenciler });

            // =========================================================
            // 3. SAYFA: DERS İŞLEMLERİ
            // =========================================================
            txtDersKodu = new MaterialTextBox2 { Location = new Point(25, 25), Width = 260 };
            txtDersAdi = new MaterialTextBox2 { Location = new Point(25, 95), Width = 260 };
            txtDersKredi = new MaterialTextBox2 { Location = new Point(25, 165), Width = 260 };

            btnDersEkle = new MaterialButton { Location = new Point(25, 240), Width = 82 };
            btnDersGuncelle = new MaterialButton { Location = new Point(113, 240), Width = 92 };
            btnDersSil = new MaterialButton { Location = new Point(211, 240), Width = 74 };

            txtDersAra = new MaterialTextBox2 { Location = new Point(315, 25), Width = 715 };
            txtDersAra.TextChanged += (s, e) =>
            {
                if (dtDerslerCache != null)
                {
                    string aranan = txtDersAra.Text.Replace("'", "''");
                    dtDerslerCache.DefaultView.RowFilter = $"DersKodu LIKE '%{aranan}%' OR DersAdi LIKE '%{aranan}%'";
                }
            };

            dgvDersler = TabloStiliOlustur(new Point(315, 90), new Size(715, 420));

            btnDersEkle.Click += BtnDersEkle_Click;
            btnDersGuncelle.Click += BtnDersGuncelle_Click;
            btnDersSil.Click += BtnDersSil_Click;
            dgvDersler.CellClick += (s, e) =>
            {
                if (e.RowIndex >= 0)
                {
                    var row = dgvDersler.Rows[e.RowIndex];
                    seciliDersId = Convert.ToInt32(row.Cells["Id"].Value);
                    txtDersKodu.Text = row.Cells["DersKodu"].Value.ToString();
                    txtDersAdi.Text = row.Cells["DersAdi"].Value.ToString();
                    txtDersKredi.Text = row.Cells["Kredi"].Value.ToString();
                }
            };
            dgvDersler.CellDoubleClick += TabloHucreKopyala;

            tabDers.Controls.AddRange(new Control[] { txtDersAra, txtDersKodu, txtDersAdi, txtDersKredi, btnDersEkle, btnDersGuncelle, btnDersSil, dgvDersler });

            // =========================================================
            // 4. SAYFA: DERS KAYDI
            // =========================================================
            cmbKayitOgrenci = new MaterialComboBox { Location = new Point(25, 25), Width = 265 };
            cmbKayitDers = new MaterialComboBox { Location = new Point(25, 95), Width = 265 };
            btnDersKaydet = new MaterialButton { Location = new Point(25, 170), Width = 265 };
            btnKayitSil = new MaterialButton { Location = new Point(25, 225), Width = 265 };

            dgvKayitlar = TabloStiliOlustur(new Point(315, 25), new Size(715, 485));

            btnDersKaydet.Click += BtnDersKaydet_Click;
            btnKayitSil.Click += BtnKayitSil_Click;

            tabKayit.Controls.AddRange(new Control[] { cmbKayitOgrenci, cmbKayitDers, btnDersKaydet, btnKayitSil, dgvKayitlar });

            // =========================================================
            // 5. SAYFA: OTOMATİK SINAV TAKVİMİ OLUŞTURUCU
            // =========================================================
            cmbSinavTuru = new MaterialComboBox { Location = new Point(25, 25), Width = 260 };
            btnSinavOlustur = new MaterialButton { Location = new Point(305, 30), Width = 240 };
            btnSinavYazdir = new MaterialButton { Location = new Point(565, 30), Width = 180 };

            dgvSinavlar = TabloStiliOlustur(new Point(25, 100), new Size(1005, 410));

            btnSinavOlustur.Click += BtnSinavOlustur_Click;
            btnSinavYazdir.Click += BtnSinavYazdir_Click;

            tabSinav.Controls.AddRange(new Control[] { cmbSinavTuru, btnSinavOlustur, btnSinavYazdir, dgvSinavlar });

            // =========================================================
            // 6. SAYFA: DÖKÜMLER, YAZDIRMA VE TRANSKRİPT
            // =========================================================
            cmbDokumTuru = new MaterialComboBox { Location = new Point(25, 25), Width = 235 };
            cmbDokumOgrenciSec = new MaterialComboBox { Location = new Point(270, 25), Width = 210, Enabled = false };
            btnDokumAl = new MaterialButton { Location = new Point(490, 30), Width = 135 };
            btnYazdir = new MaterialButton { Location = new Point(633, 30), Width = 105 };
            btnExcelAktar = new MaterialButton { Location = new Point(746, 30), Width = 130 };
            btnTranskript = new MaterialButton { Location = new Point(884, 30), Width = 146 };

            dgvDokum = TabloStiliOlustur(new Point(25, 100), new Size(1005, 410));

            cmbDokumTuru.SelectedIndexChanged += (s, e) =>
            {
                cmbDokumOgrenciSec.Enabled = (cmbDokumTuru.SelectedIndex == 1);
            };
            btnDokumAl.Click += BtnDokumAl_Click;
            btnYazdir.Click += BtnYazdir_Click;
            btnExcelAktar.Click += BtnExcelAktar_Click;
            btnTranskript.Click += BtnTranskript_Click;

            tabDokum.Controls.AddRange(new Control[] { cmbDokumTuru, cmbDokumOgrenciSec, btnDokumAl, btnYazdir, btnExcelAktar, btnTranskript, dgvDokum });

            // =========================================================
            // 7. SAYFA: KİMLİK KARTI & SİSTEM AYARLARI
            // =========================================================
            cardKimlik = new MaterialCard { Location = new Point(25, 30), Size = new Size(315, 290) };
            lblBaslikKimlik = new Label { Location = new Point(20, 20), Size = new Size(275, 30), Font = new Font("Segoe UI", 12, FontStyle.Bold) };
            cmbKartOgrenciSec = new MaterialComboBox { Location = new Point(20, 75), Width = 275 };
            btnKimlikKart = new MaterialButton { Location = new Point(20, 165), Width = 275 };
            btnKimlikKart.Click += BtnKimlikKart_Click;
            cardKimlik.Controls.AddRange(new Control[] { lblBaslikKimlik, cmbKartOgrenciSec, btnKimlikKart });

            cardGorunum = new MaterialCard { Location = new Point(370, 30), Size = new Size(315, 290) };
            lblBaslikGorunum = new Label { Location = new Point(20, 20), Size = new Size(275, 30), Font = new Font("Segoe UI", 12, FontStyle.Bold) };
            btnTema = new MaterialButton { Location = new Point(20, 85), Width = 275 };
            btnRenk = new MaterialButton { Location = new Point(20, 155), Width = 275 };
            btnTema.Click += (s, e) => TemayiDegistir();
            btnRenk.Click += (s, e) => RenkPaletiDegistir();
            cardGorunum.Controls.AddRange(new Control[] { lblBaslikGorunum, btnTema, btnRenk });

            cardVeri = new MaterialCard { Location = new Point(715, 30), Size = new Size(315, 290) };
            lblBaslikVeri = new Label { Location = new Point(20, 20), Size = new Size(275, 30), Font = new Font("Segoe UI", 12, FontStyle.Bold) };
            btnDemoVeri = new MaterialButton { Location = new Point(20, 75), Width = 275 };
            btnYedekAl = new MaterialButton { Location = new Point(20, 140), Width = 275 };
            btnTemizle = new MaterialButton { Location = new Point(20, 205), Width = 275 };
            btnDemoVeri.Click += BtnDemoVeri_Click;
            btnYedekAl.Click += BtnYedekAl_Click;
            btnTemizle.Click += BtnTemizle_Click;
            cardVeri.Controls.AddRange(new Control[] { lblBaslikVeri, btnDemoVeri, btnYedekAl, btnTemizle });

            tabAyarlar.Controls.AddRange(new Control[] { cardKimlik, cardGorunum, cardVeri });

            // Yazdırma Bileşenleri
            printDocument = new PrintDocument();
            printDocument.PrintPage += PrintDocument_PrintPage;

            kimlikDocument = new PrintDocument();
            kimlikDocument.PrintPage += KimlikDocument_PrintPage;

            transkriptDocument = new PrintDocument();
            transkriptDocument.PrintPage += TranskriptDocument_PrintPage;

            sinavDocument = new PrintDocument();
            sinavDocument.PrintPage += SinavDocument_PrintPage;

            printPreviewDialog = new PrintPreviewDialog
            {
                Width = 940,
                Height = 740
            };
        }

        private Label KartOlustur(Point konum, Color renk)
        {
            return new Label
            {
                Location = konum,
                Size = new Size(240, 105),
                BackColor = renk,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleCenter
            };
        }

        // =========================================================
        // OTOMATİK SINAV TAKVİMİ MANTIĞI
        // =========================================================
        private void BtnSinavOlustur_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (dtDerslerCache == null || dtDerslerCache.Rows.Count == 0)
            {
                MaterialMessageBox.Show(tr ? "Sınav takvimi oluşturmak için sistemde kayıtlı ders olmalıdır." : "Courses must exist to generate an exam schedule.", tr ? "Uyarı" : "Warning");
                return;
            }

            dtSinavTakvimi = new DataTable();
            dtSinavTakvimi.Columns.Add(tr ? "Ders Kodu" : "Course Code");
            dtSinavTakvimi.Columns.Add(tr ? "Ders Adı" : "Course Name");
            dtSinavTakvimi.Columns.Add(tr ? "Sınav Türü" : "Exam Type");
            dtSinavTakvimi.Columns.Add(tr ? "Tarih" : "Date");
            dtSinavTakvimi.Columns.Add(tr ? "Saat" : "Time");
            dtSinavTakvimi.Columns.Add(tr ? "Derslik / Amfi" : "Classroom");

            string[] saatler = { "09:30", "11:30", "14:00", "16:00" };
            string[] derslikler = { "Amfi-1", "Amfi-2", "B-204", "Lab-3", "C-101" };
            DateTime baslangicTarihi = DateTime.Now.AddDays(14);
            while (baslangicTarihi.DayOfWeek != DayOfWeek.Monday)
                baslangicTarihi = baslangicTarihi.AddDays(1);

            Random rnd = new Random();
            for (int i = 0; i < dtDerslerCache.Rows.Count; i++)
            {
                DataRow ders = dtDerslerCache.Rows[i];
                DateTime sinavGunu = baslangicTarihi.AddDays(i / 2);
                if (sinavGunu.DayOfWeek == DayOfWeek.Saturday) sinavGunu = sinavGunu.AddDays(2);
                if (sinavGunu.DayOfWeek == DayOfWeek.Sunday) sinavGunu = sinavGunu.AddDays(1);

                dtSinavTakvimi.Rows.Add(
                    ders["DersKodu"].ToString(),
                    ders["DersAdi"].ToString(),
                    cmbSinavTuru.Text,
                    sinavGunu.ToString("dd.MM.yyyy dddd"),
                    saatler[i % saatler.Length],
                    derslikler[rnd.Next(derslikler.Length)]
                );
            }

            dgvSinavlar.DataSource = dtSinavTakvimi;
            SystemSounds.Asterisk.Play();
        }

        private void BtnSinavYazdir_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (dtSinavTakvimi == null || dtSinavTakvimi.Rows.Count == 0)
            {
                MaterialMessageBox.Show(tr ? "Önce 'SINAV TAKVİMİ OLUŞTUR' butonuna basın." : "Click 'GENERATE EXAM SCHEDULE' first.", tr ? "Uyarı" : "Warning");
                return;
            }
            printPreviewDialog.Document = sinavDocument;
            printPreviewDialog.ShowDialog();
        }

        private void SinavDocument_PrintPage(object sender, PrintPageEventArgs e)
        {
            bool tr = (aktifDil == "TR");
            Graphics g = e.Graphics;

            g.DrawString(tr ? $"ÜNİVERSİTE {cmbSinavTuru.Text.ToUpper()} TAKVİMİ" : $"UNIVERSITY {cmbSinavTuru.Text.ToUpper()} SCHEDULE",
                new Font("Segoe UI", 15, FontStyle.Bold), Brushes.DarkBlue, 50, 50);
            g.DrawString((tr ? "Oluşturulma Tarihi: " : "Generated Date: ") + DateTime.Now.ToString("dd.MM.yyyy HH:mm"),
                new Font("Segoe UI", 10), Brushes.Gray, 50, 80);

            int y = 120;
            int[] genislikler = { 100, 220, 110, 150, 70, 90 };
            for (int i = 0; i < dtSinavTakvimi.Columns.Count; i++)
            {
                int x = 50;
                for (int k = 0; k < i; k++) x += genislikler[k];
                Rectangle rect = new Rectangle(x, y, genislikler[i], 30);
                g.FillRectangle(Brushes.LightSteelBlue, rect);
                g.DrawRectangle(Pens.Black, rect);
                g.DrawString(dtSinavTakvimi.Columns[i].ColumnName, new Font("Segoe UI", 9, FontStyle.Bold), Brushes.Black, x + 4, y + 6);
            }

            y += 30;
            foreach (DataRow row in dtSinavTakvimi.Rows)
            {
                for (int i = 0; i < dtSinavTakvimi.Columns.Count; i++)
                {
                    int x = 50;
                    for (int k = 0; k < i; k++) x += genislikler[k];
                    Rectangle rect = new Rectangle(x, y, genislikler[i], 28);
                    g.DrawRectangle(Pens.Black, rect);
                    g.DrawString(row[i].ToString(), new Font("Segoe UI", 9), Brushes.Black, x + 4, y + 6);
                }
                y += 28;
            }
        }

        // =========================================================
        // RESMİ TRANSKRİPT (NOT DÖKÜM BELGESİ) BASKI ÖNİZLEME
        // =========================================================
        private void BtnTranskript_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (cmbDokumOgrenciSec.SelectedValue == null)
            {
                MaterialMessageBox.Show(tr ? "Transkript basmak için sistemde öğrenci olmalıdır." : "A student must exist to print a transcript.", tr ? "Uyarı" : "Warning");
                return;
            }
            printPreviewDialog.Document = transkriptDocument;
            printPreviewDialog.ShowDialog();
        }

        private void TranskriptDocument_PrintPage(object sender, PrintPageEventArgs e)
        {
            bool tr = (aktifDil == "TR");
            Graphics g = e.Graphics;

            int ogrId = Convert.ToInt32(cmbDokumOgrenciSec.SelectedValue);
            string ogrNo = "", adSoyad = "", bolum = "";
            DataTable dtDersler = new DataTable();

            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                var cmd = new SQLiteCommand("SELECT OgrenciNo, AdSoyad, Bolum FROM Ogrenciler WHERE Id=@id", baglanti);
                cmd.Parameters.AddWithValue("@id", ogrId);
                using (var dr = cmd.ExecuteReader())
                {
                    if (dr.Read())
                    {
                        ogrNo = dr["OgrenciNo"].ToString();
                        adSoyad = dr["AdSoyad"].ToString();
                        bolum = dr["Bolum"].ToString();
                    }
                }

                var da = new SQLiteDataAdapter(@"
                    SELECT d.DersKodu, d.DersAdi, d.Kredi 
                    FROM DersKayitlari dk JOIN Dersler d ON dk.DersId = d.Id 
                    WHERE dk.OgrenciId = @id", baglanti);
                da.SelectCommand.Parameters.AddWithValue("@id", ogrId);
                da.Fill(dtDersler);
            }

            // Üst Antet
            g.DrawRectangle(new Pen(Color.Black, 2), 45, 45, 735, 1020);
            g.FillRectangle(Brushes.Navy, 45, 45, 735, 70);
            g.DrawString(tr ? "T.C. ÜNİVERSİTE REKTÖRLÜĞÜ - RESMİ TRANSKRİPT BELGESİ" : "OFFICIAL ACADEMIC TRANSCRIPT",
                new Font("Segoe UI", 14, FontStyle.Bold), Brushes.White, 70, 68);

            // Öğrenci Bilgi Kutusu
            Font fBold = new Font("Segoe UI", 10, FontStyle.Bold);
            Font fNorm = new Font("Segoe UI", 10, FontStyle.Regular);
            g.DrawString((tr ? "Öğrenci No: " : "Student ID: ") + ogrNo, fBold, Brushes.Black, 70, 140);
            g.DrawString((tr ? "Adı Soyadı: " : "Full Name: ") + adSoyad.ToUpper(), fBold, Brushes.Black, 70, 165);
            g.DrawString((tr ? "Bölümü: " : "Department: ") + bolum, fBold, Brushes.Black, 70, 190);
            g.DrawString((tr ? "Belge Tarihi: " : "Issue Date: ") + DateTime.Now.ToString("dd.MM.yyyy"), fNorm, Brushes.DimGray, 550, 140);

            int y = 240;
            string[] basliklar = tr
                ? new[] { "Ders Kodu", "Ders Adı", "Kredi", "Harf Notu", "Durum" }
                : new[] { "Code", "Course Name", "Credits", "Grade", "Status" };
            int[] genislik = { 110, 310, 80, 95, 95 };

            for (int i = 0; i < basliklar.Length; i++)
            {
                int x = 70;
                for (int k = 0; k < i; k++) x += genislik[k];
                Rectangle rect = new Rectangle(x, y, genislik[i], 30);
                g.FillRectangle(Brushes.LightGray, rect);
                g.DrawRectangle(Pens.Black, rect);
                g.DrawString(basliklar[i], fBold, Brushes.Black, x + 5, y + 6);
            }

            y += 30;
            string[] harfler = { "AA", "BA", "BB", "CB", "AA", "BA" };
            double[] katsayilar = { 4.0, 3.5, 3.0, 2.5, 4.0, 3.5 };
            int toplamKredi = 0;
            double toplamPuan = 0;

            for (int r = 0; r < dtDersler.Rows.Count; r++)
            {
                int kredi = Convert.ToInt32(dtDersler.Rows[r]["Kredi"]);
                string harf = harfler[(r + ogrId) % harfler.Length];
                double katsayi = katsayilar[(r + ogrId) % katsayilar.Length];

                toplamKredi += kredi;
                toplamPuan += kredi * katsayi;

                string[] satirVeri = {
                    dtDersler.Rows[r]["DersKodu"].ToString(),
                    dtDersler.Rows[r]["DersAdi"].ToString(),
                    kredi.ToString(),
                    harf,
                    tr ? "GEÇTİ" : "PASSED"
                };

                for (int i = 0; i < satirVeri.Length; i++)
                {
                    int x = 70;
                    for (int k = 0; k < i; k++) x += genislik[k];
                    Rectangle rect = new Rectangle(x, y, genislik[i], 28);
                    g.DrawRectangle(Pens.Black, rect);
                    g.DrawString(satirVeri[i], fNorm, Brushes.Black, x + 5, y + 6);
                }
                y += 28;
            }

            double gno = toplamKredi > 0 ? (toplamPuan / toplamKredi) : 0.0;
            y += 25;
            g.DrawString((tr ? $"Toplam Tamamlanan Kredi: {toplamKredi} AKTS" : $"Total Credits: {toplamKredi} ECTS"), fBold, Brushes.Black, 70, y);
            g.DrawString((tr ? $"Genel Not Ortalaması (GNO): {gno:0.00} / 4.00" : $"GPA: {gno:0.00} / 4.00"), fBold, Brushes.DarkBlue, 70, y + 25);

            g.DrawString(tr ? "Öğrenci İşleri Daire Başkanlığı (E-İmzalıdır)" : "Registrar's Office (Electronically Signed)",
                new Font("Segoe UI", 9, FontStyle.Italic), Brushes.Gray, 470, y + 70);
        }

        // =========================================================
        // VERİTABANI YEDEKLEME
        // =========================================================
        private void BtnYedekAl_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (!File.Exists("obs.db")) return;

            using (SaveFileDialog sfd = new SaveFileDialog { Filter = "SQLite Veritabanı (*.db)|*.db", FileName = "OBS_Yedek_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".db" })
            {
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    File.Copy("obs.db", sfd.FileName, true);
                    SystemSounds.Asterisk.Play();
                    MaterialMessageBox.Show(tr ? "Veritabanı yedeği başarıyla alındı!" : "Database backup created successfully!", tr ? "Yedekleme Tamam" : "Backup Complete");
                }
            }
        }

        private void PnlGrafik_Paint(object sender, PaintEventArgs e)
        {
            bool tr = (aktifDil == "TR");
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            Color yaziRengi = koyuTema ? Color.White : Color.FromArgb(40, 40, 40);
            g.DrawString(tr ? "📈 BÖLÜMLERE GÖRE ÖĞRENCİ DAĞILIMI (CANLI GRAFİK)" : "📈 STUDENT DISTRIBUTION BY DEPARTMENT (LIVE CHART)",
                new Font("Segoe UI", 12, FontStyle.Bold), new SolidBrush(yaziRengi), 20, 18);

            DataTable dtGrafik = new DataTable();
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                var da = new SQLiteDataAdapter("SELECT Bolum, COUNT(*) AS Sayi FROM Ogrenciler GROUP BY Bolum ORDER BY Sayi DESC LIMIT 6", baglanti);
                da.Fill(dtGrafik);
            }

            if (dtGrafik.Rows.Count == 0)
            {
                g.DrawString(tr ? "Grafik oluşturmak için öğrenci ekleyin veya 'Kimlik & Ayarlar' sekmesinden Demo Veri yükleyin." : "Add students or load Demo Data from 'ID Card & Settings' tab.",
                    new Font("Segoe UI", 10, FontStyle.Italic), Brushes.Gray, 20, 65);
                return;
            }

            int maxSayi = 1;
            foreach (DataRow r in dtGrafik.Rows)
                if (Convert.ToInt32(r["Sayi"]) > maxSayi) maxSayi = Convert.ToInt32(r["Sayi"]);

            Color[] barRenkleri = {
                Color.FromArgb(63, 81, 181),
                Color.FromArgb(0, 150, 136),
                Color.FromArgb(233, 30, 99),
                Color.FromArgb(255, 152, 0),
                Color.FromArgb(103, 58, 183),
                Color.FromArgb(3, 169, 244)
            };

            int y = 65;
            int maxBarGenislik = 595;

            for (int i = 0; i < dtGrafik.Rows.Count; i++)
            {
                string bolum = dtGrafik.Rows[i]["Bolum"].ToString();
                if (string.IsNullOrWhiteSpace(bolum)) bolum = tr ? "Belirtilmemiş" : "Unspecified";
                int sayi = Convert.ToInt32(dtGrafik.Rows[i]["Sayi"]);

                int barGenislik = (int)((double)sayi / maxSayi * maxBarGenislik);
                if (barGenislik < 25) barGenislik = 25;

                g.DrawString(bolum, new Font("Segoe UI", 10, FontStyle.Bold), new SolidBrush(yaziRengi), 20, y + 6);
                g.FillRectangle(new SolidBrush(koyuTema ? Color.FromArgb(65, 65, 70) : Color.FromArgb(235, 235, 240)), 260, y, maxBarGenislik, 30);
                g.FillRectangle(new SolidBrush(barRenkleri[i % barRenkleri.Length]), 260, y, barGenislik, 30);
                g.DrawString($"{sayi} " + (tr ? "Öğrenci" : "Students"), new Font("Segoe UI", 10, FontStyle.Bold), new SolidBrush(yaziRengi), 260 + maxBarGenislik + 15, y + 6);

                y += 43;
            }
        }

        private void BtnExcelAktar_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (dgvDokum.Rows.Count == 0)
            {
                MaterialMessageBox.Show(tr ? "Dışa aktarılacak veri yok. Önce döküm getirin." : "No data to export. Generate a report first.", tr ? "Uyarı" : "Warning");
                return;
            }

            using (SaveFileDialog sfd = new SaveFileDialog { Filter = "Excel CSV (*.csv)|*.csv", FileName = "OBS_Dokum_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".csv" })
            {
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    StringBuilder sb = new StringBuilder();

                    for (int i = 0; i < dgvDokum.Columns.Count; i++)
                    {
                        sb.Append(dgvDokum.Columns[i].HeaderText);
                        if (i < dgvDokum.Columns.Count - 1) sb.Append(";");
                    }
                    sb.AppendLine();

                    foreach (DataGridViewRow row in dgvDokum.Rows)
                    {
                        for (int i = 0; i < dgvDokum.Columns.Count; i++)
                        {
                            sb.Append(row.Cells[i].Value?.ToString().Replace(";", ","));
                            if (i < dgvDokum.Columns.Count - 1) sb.Append(";");
                        }
                        sb.AppendLine();
                    }

                    File.WriteAllText(sfd.FileName, sb.ToString(), Encoding.UTF8);
                    SystemSounds.Asterisk.Play();
                    MaterialMessageBox.Show(tr ? "Excel (CSV) dosyası başarıyla kaydedildi!" : "Excel (CSV) file saved successfully!", tr ? "Başarılı" : "Success");
                }
            }
        }

        private void BtnTemizle_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            var onay = MaterialMessageBox.Show(
                tr ? "Tüm öğrenci, ders ve kayıt verileri silinecek. Emin misiniz?" : "All student, course, and enrollment records will be deleted. Are you sure?",
                tr ? "Veritabanını Sıfırla" : "Reset Database",
                MessageBoxButtons.YesNo, false);

            if (onay == DialogResult.Yes)
            {
                using (var baglanti = new SQLiteConnection(dbYolu))
                {
                    baglanti.Open();
                    new SQLiteCommand("DELETE FROM DersKayitlari; DELETE FROM Ogrenciler; DELETE FROM Dersler;", baglanti).ExecuteNonQuery();
                }
                dgvDokum.DataSource = null;
                dgvSinavlar.DataSource = null;
                TumVerileriYenile();
                SystemSounds.Hand.Play();
            }
        }

        private void TabloHucreKopyala(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && e.ColumnIndex >= 0)
            {
                var dgv = sender as DataGridView;
                string val = dgv.Rows[e.RowIndex].Cells[e.ColumnIndex].Value?.ToString();
                if (!string.IsNullOrEmpty(val))
                {
                    Clipboard.SetText(val);
                    SystemSounds.Asterisk.Play();
                    bool tr = (aktifDil == "TR");
                    MaterialMessageBox.Show(tr ? $"Panoya kopyalandı: {val}" : $"Copied to clipboard: {val}", tr ? "Bilgi" : "Info");
                }
            }
        }

        private void RenkPaletiDegistir()
        {
            renkIndex = (renkIndex + 1) % 4;
            var skinManager = MaterialSkinManager.Instance;
            Color barRengi;

            switch (renkIndex)
            {
                case 1:
                    skinManager.ColorScheme = new ColorScheme(Primary.Teal600, Primary.Teal800, Primary.Teal200, Accent.Amber200, TextShade.WHITE);
                    barRengi = Color.FromArgb(0, 105, 92);
                    break;
                case 2:
                    skinManager.ColorScheme = new ColorScheme(Primary.Red700, Primary.Red900, Primary.Red200, Accent.LightBlue200, TextShade.WHITE);
                    barRengi = Color.FromArgb(183, 28, 28);
                    break;
                case 3:
                    skinManager.ColorScheme = new ColorScheme(Primary.DeepPurple600, Primary.DeepPurple800, Primary.DeepPurple200, Accent.Green200, TextShade.WHITE);
                    barRengi = Color.FromArgb(69, 39, 160);
                    break;
                default:
                    skinManager.ColorScheme = new ColorScheme(Primary.Indigo600, Primary.Indigo800, Primary.Indigo200, Accent.Pink200, TextShade.WHITE);
                    barRengi = Color.FromArgb(48, 63, 159);
                    break;
            }

            lblSaat.Parent.BackColor = barRengi;
            lblIstatistik.Parent.BackColor = barRengi;
            this.Refresh();
        }

        private void TemayiDegistir()
        {
            koyuTema = !koyuTema;
            var skinManager = MaterialSkinManager.Instance;
            skinManager.Theme = koyuTema ? MaterialSkinManager.Themes.DARK : MaterialSkinManager.Themes.LIGHT;

            Color arkaPlan = koyuTema ? Color.FromArgb(45, 45, 48) : Color.White;
            Color yaziRengi = koyuTema ? Color.White : Color.Black;
            Color baslikArkaPlan = koyuTema ? Color.FromArgb(30, 30, 30) : Color.FromArgb(240, 240, 240);

            pnlGrafik.BackColor = arkaPlan;
            pnlGrafik.Invalidate();

            lblBaslikKimlik.ForeColor = yaziRengi;
            lblBaslikGorunum.ForeColor = yaziRengi;
            lblBaslikVeri.ForeColor = yaziRengi;

            foreach (var dgv in new[] { dgvOgrenciler, dgvDersler, dgvKayitlar, dgvSinavlar, dgvDokum })
            {
                dgv.BackgroundColor = arkaPlan;
                dgv.DefaultCellStyle.BackColor = arkaPlan;
                dgv.DefaultCellStyle.ForeColor = yaziRengi;
                dgv.ColumnHeadersDefaultCellStyle.BackColor = baslikArkaPlan;
                dgv.ColumnHeadersDefaultCellStyle.ForeColor = yaziRengi;
                dgv.EnableHeadersVisualStyles = false;
            }

            AyarButonMetinleriniGuncelle();
            this.Refresh();
        }

        private void AyarButonMetinleriniGuncelle()
        {
            bool tr = (aktifDil == "TR");
            btnTema.Text = koyuTema ? (tr ? "AÇIK TEMAYA GEÇ" : "SWITCH TO LIGHT") : (tr ? "KOYU TEMAYA GEÇ" : "SWITCH TO DARK");
            btnRenk.Text = tr ? "RENK PALETİ DEĞİŞTİR" : "CHANGE COLOR THEME";
            btnDemoVeri.Text = tr ? "ÖRNEK (DEMO) VERİ YÜKLE" : "LOAD DEMO DATA";
            btnYedekAl.Text = tr ? "VERİTABANI YEDEĞİ AL" : "BACKUP DATABASE";
            btnTemizle.Text = tr ? "TÜM VERİLERİ SIFIRLA" : "RESET ALL DATA";
        }

        private void DiliUygula(string dil)
        {
            aktifDil = dil;
            bool tr = (dil == "TR");

            this.Text = tr ? "OBS - Öğrenci Bilgi Sistemi" : "SIS - Student Information System";
            AyarButonMetinleriniGuncelle();

            // Sekme Başlıkları
            tabOzet.Text = tr ? "Genel Bakış" : "Dashboard";
            tabOgrenci.Text = tr ? "Öğrenciler" : "Students";
            tabDers.Text = tr ? "Dersler" : "Courses";
            tabKayit.Text = tr ? "Ders Kaydı" : "Enrollment";
            tabSinav.Text = tr ? "Sınav Takvimi" : "Exam Schedule";
            tabDokum.Text = tr ? "Dökümler & Yazdır" : "Reports & Print";
            tabAyarlar.Text = tr ? "Kimlik & Ayarlar" : "ID Card & Settings";
            tabSelector.Invalidate();

            // Öğrenciler
            txtOgrAra.Hint = tr ? "🔍 Öğrenci Ara (No, Ad Soyad veya Bölüm)..." : "🔍 Search Student (ID, Name or Dept)...";
            txtOgrNo.Hint = tr ? "Öğrenci No" : "Student ID";
            txtOgrAd.Hint = tr ? "Adı Soyadı" : "Full Name";
            txtOgrBolum.Hint = tr ? "Bölümü" : "Department";
            btnOgrEkle.Text = tr ? "EKLE" : "ADD";
            btnOgrGuncelle.Text = tr ? "DÜZENLE" : "EDIT";
            btnOgrSil.Text = tr ? "SİL" : "DELETE";

            // Dersler
            txtDersAra.Hint = tr ? "🔍 Ders Ara (Ders Kodu veya Ders Adı)..." : "🔍 Search Course (Code or Name)...";
            txtDersKodu.Hint = tr ? "Ders Kodu (Örn: BİL101)" : "Course Code (e.g. CS101)";
            txtDersAdi.Hint = tr ? "Ders Adı" : "Course Name";
            txtDersKredi.Hint = tr ? "Kredi (Sayı)" : "Credits (Number)";
            btnDersEkle.Text = tr ? "EKLE" : "ADD";
            btnDersGuncelle.Text = tr ? "DÜZENLE" : "EDIT";
            btnDersSil.Text = tr ? "SİL" : "DELETE";

            // Kayıt
            cmbKayitOgrenci.Hint = tr ? "Öğrenci Seçin" : "Select Student";
            cmbKayitDers.Hint = tr ? "Ders Seçin" : "Select Course";
            btnDersKaydet.Text = tr ? "DERSİ ÖĞRENCİYE ATA" : "ASSIGN COURSE TO STUDENT";
            btnKayitSil.Text = tr ? "SEÇİLİ KAYDI SİL" : "DELETE SELECTED RECORD";

            // Sınav Takvimi
            int sinavIdx = cmbSinavTuru.SelectedIndex >= 0 ? cmbSinavTuru.SelectedIndex : 0;
            cmbSinavTuru.Hint = tr ? "Sınav Dönemi Seçin" : "Select Exam Period";
            cmbSinavTuru.Items.Clear();
            if (tr)
                cmbSinavTuru.Items.AddRange(new object[] { "Vize Sınavları", "Final Sınavları", "Bütünleme Sınavları" });
            else
                cmbSinavTuru.Items.AddRange(new object[] { "Midterm Exams", "Final Exams", "Makeup Exams" });
            cmbSinavTuru.SelectedIndex = sinavIdx;
            btnSinavOlustur.Text = tr ? "SINAV TAKVİMİ OLUŞTUR" : "GENERATE SCHEDULE";
            btnSinavYazdir.Text = tr ? "TAKVİMİ YAZDIR" : "PRINT SCHEDULE";

            // Dökümler
            int seciliIndex = cmbDokumTuru.SelectedIndex >= 0 ? cmbDokumTuru.SelectedIndex : 0;
            cmbDokumTuru.Hint = tr ? "Döküm Türü Seçin" : "Select Report Type";
            cmbDokumTuru.Items.Clear();
            if (tr)
            {
                cmbDokumTuru.Items.AddRange(new object[] {
                    "1 - Tüm Öğrenci Listesi",
                    "2 - Seçili Öğrencinin Aldığı Dersler",
                    "3 - Tüm Derslerin Dökümü"
                });
            }
            else
            {
                cmbDokumTuru.Items.AddRange(new object[] {
                    "1 - All Students List",
                    "2 - Courses Taken by Selected Student",
                    "3 - All Courses Report"
                });
            }
            cmbDokumTuru.SelectedIndex = seciliIndex;
            cmbDokumOgrenciSec.Hint = tr ? "Öğrenci Seçin" : "Select Student";
            btnDokumAl.Text = tr ? "DÖKÜMÜ GETİR" : "GENERATE";
            btnYazdir.Text = tr ? "YAZDIR" : "PRINT";
            btnExcelAktar.Text = tr ? "EXCEL'E AKTAR" : "EXPORT CSV";
            btnTranskript.Text = tr ? "TRANSKRİPT BAS" : "TRANSCRIPT";

            // Kimlik & Ayarlar
            lblBaslikKimlik.Text = tr ? "🪪 Öğrenci Kimlik Kartı" : "🪪 Student ID Card";
            cmbKartOgrenciSec.Hint = tr ? "Kartı Basılacak Öğrenci" : "Select Student for ID";
            btnKimlikKart.Text = tr ? "KİMLİK KARTI BASKI ÖNİZLEME" : "PREVIEW ID CARD";

            lblBaslikGorunum.Text = tr ? "🎨 Görünüm ve Tema" : "🎨 Appearance & Theme";
            lblBaslikVeri.Text = tr ? "🗄️ Veritabanı İşlemleri" : "🗄️ Database Operations";

            TabloBasliklariniGuncelle();
            IstatistikleriGuncelle();
            pnlGrafik.Invalidate();
            if (dgvDokum.DataSource != null)
                BtnDokumAl_Click(null, null);

            this.Refresh();
        }

        private void IstatistikleriGuncelle()
        {
            bool tr = (aktifDil == "TR");
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                int ogrSayisi = Convert.ToInt32(new SQLiteCommand("SELECT COUNT(*) FROM Ogrenciler", baglanti).ExecuteScalar());
                int dersSayisi = Convert.ToInt32(new SQLiteCommand("SELECT COUNT(*) FROM Dersler", baglanti).ExecuteScalar());
                int kayitSayisi = Convert.ToInt32(new SQLiteCommand("SELECT COUNT(*) FROM DersKayitlari", baglanti).ExecuteScalar());
                double ortKredi = Convert.ToDouble(new SQLiteCommand("SELECT IFNULL(AVG(Kredi), 0) FROM Dersler", baglanti).ExecuteScalar());

                var popCmd = new SQLiteCommand(@"
                    SELECT d.DersAdi FROM DersKayitlari dk 
                    JOIN Dersler d ON dk.DersId = d.Id 
                    GROUP BY d.Id ORDER BY COUNT(*) DESC LIMIT 1", baglanti);
                string populerDers = popCmd.ExecuteScalar()?.ToString() ?? (tr ? "Henüz Yok" : "None Yet");

                lblKartOgr.Text = tr ? $"👨‍🎓 TOPLAM ÖĞRENCİ\n\n{ogrSayisi}" : $"👨‍🎓 TOTAL STUDENTS\n\n{ogrSayisi}";
                lblKartDers.Text = tr ? $"📚 AÇILAN DERS\n\n{dersSayisi}" : $"📚 TOTAL COURSES\n\n{dersSayisi}";
                lblKartKayit.Text = tr ? $"📝 AKTİF KAYIT\n\n{kayitSayisi}" : $"📝 ENROLLMENTS\n\n{kayitSayisi}";
                lblKartOrtKredi.Text = tr ? $"⭐ ORTALAMA KREDİ\n\n{ortKredi:0.0}" : $"⭐ AVG CREDITS\n\n{ortKredi:0.0}";

                lblIstatistik.Text = tr
                    ? $"📊 CANLI ÖZET   |   Öğrenci: {ogrSayisi}   •   Ders: {dersSayisi}   •   Kayıt: {kayitSayisi}   •   En Popüler Ders: {populerDers}"
                    : $"📊 LIVE SUMMARY   |   Students: {ogrSayisi}   •   Courses: {dersSayisi}   •   Enrollments: {kayitSayisi}   •   Top Course: {populerDers}";
            }
            pnlGrafik.Invalidate();
        }

        private void BtnDemoVeri_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                new SQLiteCommand(@"
                    INSERT INTO Ogrenciler (OgrenciNo, AdSoyad, Bolum) VALUES 
                    ('2026101', 'Ahmet Yılmaz', 'Bilgisayar Mühendisliği'),
                    ('2026102', 'Zeynep Kaya', 'Yazılım Mühendisliği'),
                    ('2026103', 'Mehmet Demir', 'Bilgisayar Mühendisliği'),
                    ('2026104', 'Elif Şahin', 'Yapay Zeka Mühendisliği'),
                    ('2026105', 'Caner Öztürk', 'Endüstri Mühendisliği'),
                    ('2026106', 'Selin Arslan', 'Yazılım Mühendisliği'),
                    ('2026107', 'Burak Çelik', 'Bilgisayar Mühendisliği');

                    INSERT INTO Dersler (DersKodu, DersAdi, Kredi) VALUES 
                    ('BİL101', 'Nesne Yönelimli Programlama', 5),
                    ('MAT102', 'Lineer Cebir', 4),
                    ('VER201', 'Veritabanı Yönetim Sistemleri', 5),
                    ('YAP301', 'Makine Öğrenmesi', 6);
                ", baglanti).ExecuteNonQuery();

                new SQLiteCommand(@"
                    INSERT INTO DersKayitlari (OgrenciId, DersId)
                    SELECT o.Id, d.Id FROM Ogrenciler o, Dersler d
                    WHERE (o.OgrenciNo = '2026101' AND d.DersKodu IN ('BİL101', 'VER201', 'YAP301'))
                       OR (o.OgrenciNo = '2026102' AND d.DersKodu IN ('BİL101', 'MAT102'))
                       OR (o.OgrenciNo = '2026103' AND d.DersKodu IN ('BİL101', 'VER201'))
                       OR (o.OgrenciNo = '2026104' AND d.DersKodu IN ('YAP301', 'VER201'));
                ", baglanti).ExecuteNonQuery();
            }

            TumVerileriYenile();
            SystemSounds.Exclamation.Play();
            MaterialMessageBox.Show(tr ? "Örnek öğrenci, ders ve kayıt verileri başarıyla yüklendi!" : "Sample students, courses, and enrollments loaded!", tr ? "Demo Hazır" : "Demo Ready");
        }

        private void TabloBasliklariniGuncelle()
        {
            bool tr = (aktifDil == "TR");

            if (dgvOgrenciler.Columns.Contains("OgrenciNo"))
            {
                dgvOgrenciler.Columns["OgrenciNo"].HeaderText = tr ? "Öğrenci No" : "Student ID";
                dgvOgrenciler.Columns["AdSoyad"].HeaderText = tr ? "Adı Soyadı" : "Full Name";
                dgvOgrenciler.Columns["Bolum"].HeaderText = tr ? "Bölüm" : "Department";
            }

            if (dgvDersler.Columns.Contains("DersKodu"))
            {
                dgvDersler.Columns["DersKodu"].HeaderText = tr ? "Ders Kodu" : "Course Code";
                dgvDersler.Columns["DersAdi"].HeaderText = tr ? "Ders Adı" : "Course Name";
                dgvDersler.Columns["Kredi"].HeaderText = tr ? "Kredi" : "Credits";
            }

            if (dgvKayitlar.Columns.Contains("OgrenciNo"))
            {
                dgvKayitlar.Columns["OgrenciNo"].HeaderText = tr ? "Öğrenci No" : "Student ID";
                dgvKayitlar.Columns["Ogrenci"].HeaderText = tr ? "Öğrenci" : "Student";
                dgvKayitlar.Columns["DersKodu"].HeaderText = tr ? "Ders Kodu" : "Course Code";
                dgvKayitlar.Columns["Ders"].HeaderText = tr ? "Ders" : "Course";
                dgvKayitlar.Columns["Kredi"].HeaderText = tr ? "Kredi" : "Credits";
            }
        }

        private DataGridView TabloStiliOlustur(Point konum, Size boyut)
        {
            return new DataGridView
            {
                Location = konum,
                Size = boyut,
                ReadOnly = true,
                AllowUserToAddRows = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };
        }

        private void VeritabaniOlustur()
        {
            if (!File.Exists("obs.db"))
                SQLiteConnection.CreateFile("obs.db");

            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                new SQLiteCommand(@"
                    CREATE TABLE IF NOT EXISTS Ogrenciler (
                        Id INTEGER PRIMARY KEY AUTOINCREMENT,
                        OgrenciNo TEXT NOT NULL,
                        AdSoyad TEXT NOT NULL,
                        Bolum TEXT NOT NULL
                    );
                    CREATE TABLE IF NOT EXISTS Dersler (
                        Id INTEGER PRIMARY KEY AUTOINCREMENT,
                        DersKodu TEXT NOT NULL,
                        DersAdi TEXT NOT NULL,
                        Kredi INTEGER NOT NULL
                    );
                    CREATE TABLE IF NOT EXISTS DersKayitlari (
                        Id INTEGER PRIMARY KEY AUTOINCREMENT,
                        OgrenciId INTEGER NOT NULL,
                        DersId INTEGER NOT NULL
                    );", baglanti).ExecuteNonQuery();
            }
        }

        private void TumVerileriYenile()
        {
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                var daOgr = new SQLiteDataAdapter("SELECT * FROM Ogrenciler", baglanti);
                dtOgrencilerCache = new DataTable();
                daOgr.Fill(dtOgrencilerCache);
                dgvOgrenciler.DataSource = dtOgrencilerCache;

                cmbKayitOgrenci.DataSource = dtOgrencilerCache.Copy();
                cmbKayitOgrenci.DisplayMember = "AdSoyad";
                cmbKayitOgrenci.ValueMember = "Id";

                cmbDokumOgrenciSec.DataSource = dtOgrencilerCache.Copy();
                cmbDokumOgrenciSec.DisplayMember = "AdSoyad";
                cmbDokumOgrenciSec.ValueMember = "Id";

                cmbKartOgrenciSec.DataSource = dtOgrencilerCache.Copy();
                cmbKartOgrenciSec.DisplayMember = "AdSoyad";
                cmbKartOgrenciSec.ValueMember = "Id";

                var daDers = new SQLiteDataAdapter("SELECT * FROM Dersler", baglanti);
                dtDerslerCache = new DataTable();
                daDers.Fill(dtDerslerCache);
                dgvDersler.DataSource = dtDerslerCache;

                cmbKayitDers.DataSource = dtDerslerCache.Copy();
                cmbKayitDers.DisplayMember = "DersAdi";
                cmbKayitDers.ValueMember = "Id";

                string kayitSorgu = @"
                    SELECT dk.Id, o.OgrenciNo, o.AdSoyad AS Ogrenci, d.DersKodu, d.DersAdi AS Ders, d.Kredi
                    FROM DersKayitlari dk
                    JOIN Ogrenciler o ON dk.OgrenciId = o.Id
                    JOIN Dersler d ON dk.DersId = d.Id";
                var daKayit = new SQLiteDataAdapter(kayitSorgu, baglanti);
                var dtKayit = new DataTable();
                daKayit.Fill(dtKayit);
                dgvKayitlar.DataSource = dtKayit;
            }
            TabloBasliklariniGuncelle();
            IstatistikleriGuncelle();
        }

        private void BtnOgrEkle_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (string.IsNullOrWhiteSpace(txtOgrNo.Text) || string.IsNullOrWhiteSpace(txtOgrAd.Text))
            {
                MaterialMessageBox.Show(tr ? "Öğrenci No ve Ad Soyad boş bırakılamaz." : "Student ID and Full Name cannot be empty.", tr ? "Uyarı" : "Warning");
                return;
            }
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                var cmd = new SQLiteCommand("INSERT INTO Ogrenciler (OgrenciNo, AdSoyad, Bolum) VALUES (@no, @ad, @bolum)", baglanti);
                cmd.Parameters.AddWithValue("@no", txtOgrNo.Text);
                cmd.Parameters.AddWithValue("@ad", txtOgrAd.Text);
                cmd.Parameters.AddWithValue("@bolum", txtOgrBolum.Text);
                cmd.ExecuteNonQuery();
            }
            txtOgrNo.Clear(); txtOgrAd.Clear(); txtOgrBolum.Clear(); seciliOgrId = 0;
            TumVerileriYenile();
        }

        private void BtnOgrGuncelle_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (seciliOgrId == 0) { MaterialMessageBox.Show(tr ? "Listeden öğrenci seçin." : "Select a student from the list.", tr ? "Uyarı" : "Warning"); return; }
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                var cmd = new SQLiteCommand("UPDATE Ogrenciler SET OgrenciNo=@no, AdSoyad=@ad, Bolum=@bolum WHERE Id=@id", baglanti);
                cmd.Parameters.AddWithValue("@no", txtOgrNo.Text);
                cmd.Parameters.AddWithValue("@ad", txtOgrAd.Text);
                cmd.Parameters.AddWithValue("@bolum", txtOgrBolum.Text);
                cmd.Parameters.AddWithValue("@id", seciliOgrId);
                cmd.ExecuteNonQuery();
            }
            txtOgrNo.Clear(); txtOgrAd.Clear(); txtOgrBolum.Clear(); seciliOgrId = 0;
            TumVerileriYenile();
        }

        private void BtnOgrSil_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (seciliOgrId == 0) { MaterialMessageBox.Show(tr ? "Listeden öğrenci seçin." : "Select a student from the list.", tr ? "Uyarı" : "Warning"); return; }
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                var cmd = new SQLiteCommand("DELETE FROM Ogrenciler WHERE Id=@id; DELETE FROM DersKayitlari WHERE OgrenciId=@id;", baglanti);
                cmd.Parameters.AddWithValue("@id", seciliOgrId);
                cmd.ExecuteNonQuery();
            }
            txtOgrNo.Clear(); txtOgrAd.Clear(); txtOgrBolum.Clear(); seciliOgrId = 0;
            TumVerileriYenile();
        }

        private void BtnDersEkle_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (string.IsNullOrWhiteSpace(txtDersKodu.Text) || string.IsNullOrWhiteSpace(txtDersAdi.Text) || !int.TryParse(txtDersKredi.Text, out int kredi))
            {
                MaterialMessageBox.Show(tr ? "Ders bilgilerini doğru giriniz (Kredi sayı olmalıdır)." : "Enter valid course details (Credits must be a number).", tr ? "Uyarı" : "Warning");
                return;
            }
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                var cmd = new SQLiteCommand("INSERT INTO Dersler (DersKodu, DersAdi, Kredi) VALUES (@kod, @ad, @kredi)", baglanti);
                cmd.Parameters.AddWithValue("@kod", txtDersKodu.Text);
                cmd.Parameters.AddWithValue("@ad", txtDersAdi.Text);
                cmd.Parameters.AddWithValue("@kredi", kredi);
                cmd.ExecuteNonQuery();
            }
            txtDersKodu.Clear(); txtDersAdi.Clear(); txtDersKredi.Clear(); seciliDersId = 0;
            TumVerileriYenile();
        }

        private void BtnDersGuncelle_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (seciliDersId == 0 || !int.TryParse(txtDersKredi.Text, out int kredi))
            {
                MaterialMessageBox.Show(tr ? "Listeden ders seçin ve krediyi sayı olarak girin." : "Select a course and enter credits as a number.", tr ? "Uyarı" : "Warning");
                return;
            }
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                var cmd = new SQLiteCommand("UPDATE Dersler SET DersKodu=@kod, DersAdi=@ad, Kredi=@kredi WHERE Id=@id", baglanti);
                cmd.Parameters.AddWithValue("@kod", txtDersKodu.Text);
                cmd.Parameters.AddWithValue("@ad", txtDersAdi.Text);
                cmd.Parameters.AddWithValue("@kredi", kredi);
                cmd.Parameters.AddWithValue("@id", seciliDersId);
                cmd.ExecuteNonQuery();
            }
            txtDersKodu.Clear(); txtDersAdi.Clear(); txtDersKredi.Clear(); seciliDersId = 0;
            TumVerileriYenile();
        }

        private void BtnDersSil_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (seciliDersId == 0) { MaterialMessageBox.Show(tr ? "Listeden ders seçin." : "Select a course from the list.", tr ? "Uyarı" : "Warning"); return; }
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                var cmd = new SQLiteCommand("DELETE FROM Dersler WHERE Id=@id; DELETE FROM DersKayitlari WHERE DersId=@id;", baglanti);
                cmd.Parameters.AddWithValue("@id", seciliDersId);
                cmd.ExecuteNonQuery();
            }
            txtDersKodu.Clear(); txtDersAdi.Clear(); txtDersKredi.Clear(); seciliDersId = 0;
            TumVerileriYenile();
        }

        private void BtnDersKaydet_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (cmbKayitOgrenci.SelectedValue == null || cmbKayitDers.SelectedValue == null)
            {
                MaterialMessageBox.Show(tr ? "Önce öğrenci ve ders eklemelisiniz." : "You must add a student and a course first.", tr ? "Uyarı" : "Warning");
                return;
            }
            int ogrId = Convert.ToInt32(cmbKayitOgrenci.SelectedValue);
            int dersId = Convert.ToInt32(cmbKayitDers.SelectedValue);

            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                var kontrol = new SQLiteCommand("SELECT COUNT(*) FROM DersKayitlari WHERE OgrenciId=@o AND DersId=@d", baglanti);
                kontrol.Parameters.AddWithValue("@o", ogrId);
                kontrol.Parameters.AddWithValue("@d", dersId);
                if (Convert.ToInt32(kontrol.ExecuteScalar()) > 0)
                {
                    MaterialMessageBox.Show(tr ? "Bu öğrenci bu derse zaten kayıtlı!" : "This student is already enrolled in this course!", tr ? "Uyarı" : "Warning");
                    return;
                }

                var cmd = new SQLiteCommand("INSERT INTO DersKayitlari (OgrenciId, DersId) VALUES (@o, @d)", baglanti);
                cmd.Parameters.AddWithValue("@o", ogrId);
                cmd.Parameters.AddWithValue("@d", dersId);
                cmd.ExecuteNonQuery();
            }
            TumVerileriYenile();
            MaterialMessageBox.Show(tr ? "Ders kaydı tamamlandı." : "Course enrollment completed.", tr ? "Bilgi" : "Info");
        }

        private void BtnKayitSil_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (dgvKayitlar.SelectedRows.Count == 0) { MaterialMessageBox.Show(tr ? "Silinecek kaydı tablodan seçin." : "Select the record to delete from the table.", tr ? "Uyarı" : "Warning"); return; }
            int kayitId = Convert.ToInt32(dgvKayitlar.SelectedRows[0].Cells["Id"].Value);

            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                var cmd = new SQLiteCommand("DELETE FROM DersKayitlari WHERE Id=@id", baglanti);
                cmd.Parameters.AddWithValue("@id", kayitId);
                cmd.ExecuteNonQuery();
            }
            TumVerileriYenile();
        }

        private void BtnDokumAl_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                string sorgu = "";
                var cmd = new SQLiteCommand(baglanti);

                if (cmbDokumTuru.SelectedIndex == 0)
                {
                    sorgu = tr
                        ? "SELECT OgrenciNo AS [Öğrenci No], AdSoyad AS [Adı Soyadı], Bolum AS [Bölüm] FROM Ogrenciler"
                        : "SELECT OgrenciNo AS [Student ID], AdSoyad AS [Full Name], Bolum AS [Department] FROM Ogrenciler";
                }
                else if (cmbDokumTuru.SelectedIndex == 1)
                {
                    if (cmbDokumOgrenciSec.SelectedValue == null) return;
                    sorgu = tr
                        ? @"SELECT o.OgrenciNo AS [Öğrenci No], o.AdSoyad AS [Öğrenci], d.DersKodu AS [Ders Kodu], d.DersAdi AS [Ders Adı], d.Kredi
                            FROM DersKayitlari dk
                            JOIN Ogrenciler o ON dk.OgrenciId = o.Id
                            JOIN Dersler d ON dk.DersId = d.Id
                            WHERE o.Id = @ogrId"
                        : @"SELECT o.OgrenciNo AS [Student ID], o.AdSoyad AS [Student], d.DersKodu AS [Course Code], d.DersAdi AS [Course Name], d.Kredi AS [Credits]
                            FROM DersKayitlari dk
                            JOIN Ogrenciler o ON dk.OgrenciId = o.Id
                            JOIN Dersler d ON dk.DersId = d.Id
                            WHERE o.Id = @ogrId";
                    cmd.Parameters.AddWithValue("@ogrId", Convert.ToInt32(cmbDokumOgrenciSec.SelectedValue));
                }
                else if (cmbDokumTuru.SelectedIndex == 2)
                {
                    sorgu = tr
                        ? "SELECT DersKodu AS [Ders Kodu], DersAdi AS [Ders Adı], Kredi FROM Dersler"
                        : "SELECT DersKodu AS [Course Code], DersAdi AS [Course Name], Kredi AS [Credits] FROM Dersler";
                }

                cmd.CommandText = sorgu;
                var da = new SQLiteDataAdapter(cmd);
                var dt = new DataTable();
                da.Fill(dt);
                dgvDokum.DataSource = dt;
            }
        }

        private void BtnYazdir_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (dgvDokum.Rows.Count == 0)
            {
                MaterialMessageBox.Show(tr ? "Yazdırılacak veri bulunamadı. Önce döküm getirin." : "No data to print. Generate a report first.", tr ? "Uyarı" : "Warning");
                return;
            }

            yazdirilanSatirIndex = 0;
            printPreviewDialog.Document = printDocument;
            printPreviewDialog.ShowDialog();
        }

        private void BtnKimlikKart_Click(object sender, EventArgs e)
        {
            bool tr = (aktifDil == "TR");
            if (cmbKartOgrenciSec.SelectedValue == null)
            {
                MaterialMessageBox.Show(tr ? "Kimlik kartı basmak için sistemde kayıtlı öğrenci olmalıdır." : "A student must exist to print an ID card.", tr ? "Uyarı" : "Warning");
                return;
            }

            printPreviewDialog.Document = kimlikDocument;
            printPreviewDialog.ShowDialog();
        }

        private void KimlikDocument_PrintPage(object sender, PrintPageEventArgs e)
        {
            bool tr = (aktifDil == "TR");
            Graphics g = e.Graphics;

            int ogrId = Convert.ToInt32(cmbKartOgrenciSec.SelectedValue);
            string ogrNo = "", adSoyad = "", bolum = "";
            int toplamKredi = 0;

            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                baglanti.Open();
                var cmd = new SQLiteCommand("SELECT OgrenciNo, AdSoyad, Bolum FROM Ogrenciler WHERE Id=@id", baglanti);
                cmd.Parameters.AddWithValue("@id", ogrId);
                using (var dr = cmd.ExecuteReader())
                {
                    if (dr.Read())
                    {
                        ogrNo = dr["OgrenciNo"].ToString();
                        adSoyad = dr["AdSoyad"].ToString();
                        bolum = dr["Bolum"].ToString();
                    }
                }

                var krediCmd = new SQLiteCommand("SELECT IFNULL(SUM(d.Kredi), 0) FROM DersKayitlari dk JOIN Dersler d ON dk.DersId = d.Id WHERE dk.OgrenciId=@id", baglanti);
                krediCmd.Parameters.AddWithValue("@id", ogrId);
                toplamKredi = Convert.ToInt32(krediCmd.ExecuteScalar());
            }

            Rectangle kart = new Rectangle(120, 120, 560, 340);
            g.FillRectangle(Brushes.WhiteSmoke, kart);
            g.DrawRectangle(new Pen(Color.DarkBlue, 3), kart);

            g.FillRectangle(Brushes.DarkBlue, new Rectangle(120, 120, 560, 65));
            g.DrawString(tr ? "T.C. ÜNİVERSİTE ÖĞRENCİ KİMLİK KARTI" : "UNIVERSITY STUDENT ID CARD",
                new Font("Segoe UI", 14, FontStyle.Bold), Brushes.White, 140, 138);

            Rectangle foto = new Rectangle(145, 205, 130, 160);
            g.FillRectangle(Brushes.LightGray, foto);
            g.DrawRectangle(Pens.Gray, foto);
            g.DrawString(tr ? "FOTOĞRAF" : "PHOTO", new Font("Segoe UI", 10, FontStyle.Bold), Brushes.DimGray, 170, 275);

            Font etiketFont = new Font("Segoe UI", 9, FontStyle.Bold);
            Font degerFont = new Font("Segoe UI", 12, FontStyle.Bold);

            g.DrawString(tr ? "ÖĞRENCİ NUMARASI:" : "STUDENT ID:", etiketFont, Brushes.Gray, 300, 205);
            g.DrawString(ogrNo, degerFont, Brushes.Black, 300, 222);

            g.DrawString(tr ? "ADI SOYADI:" : "FULL NAME:", etiketFont, Brushes.Gray, 300, 255);
            g.DrawString(adSoyad.ToUpper(), degerFont, Brushes.Black, 300, 272);

            g.DrawString(tr ? "BÖLÜMÜ:" : "DEPARTMENT:", etiketFont, Brushes.Gray, 300, 305);
            g.DrawString(bolum, new Font("Segoe UI", 11, FontStyle.Regular), Brushes.Black, 300, 322);

            g.DrawString(tr ? $"AKTİF DÖNEM KREDİSİ: {toplamKredi} AKTS" : $"ACTIVE CREDITS: {toplamKredi} ECTS",
                new Font("Segoe UI", 10, FontStyle.Bold), Brushes.DarkGreen, 300, 355);

            Random rnd = new Random(ogrId * 123);
            int bx = 145;
            for (int i = 0; i < 65; i++)
            {
                int kalinlik = rnd.Next(1, 5);
                g.FillRectangle(Brushes.Black, bx, 390, kalinlik, 42);
                bx += kalinlik + rnd.Next(2, 5);
            }
            g.DrawString($"*{ogrNo}*", new Font("Consolas", 10, FontStyle.Bold), Brushes.Black, 520, 405);
        }

        private void PrintDocument_PrintPage(object sender, PrintPageEventArgs e)
        {
            bool tr = (aktifDil == "TR");
            Graphics g = e.Graphics;

            Font baslikFont = new Font("Segoe UI", 14, FontStyle.Bold);
            Font altBaslikFont = new Font("Segoe UI", 10, FontStyle.Regular);
            Font tabloBaslikFont = new Font("Segoe UI", 10, FontStyle.Bold);
            Font icerikFont = new Font("Segoe UI", 10, FontStyle.Regular);

            int solBosluk = 50;
            int ustBosluk = 50;
            int satirYukseklik = 30;

            string raporBaslik = cmbDokumTuru.Text;
            g.DrawString(raporBaslik, baslikFont, Brushes.Black, solBosluk, ustBosluk);

            string tarihMetni = (tr ? "Tarih: " : "Date: ") + DateTime.Now.ToString("dd.MM.yyyy HH:mm");
            g.DrawString(tarihMetni, altBaslikFont, Brushes.Gray, solBosluk, ustBosluk + 28);

            ustBosluk += 65;

            int sutunSayisi = dgvDokum.Columns.Count;
            int sutunGenislik = (e.PageBounds.Width - (solBosluk * 2)) / sutunSayisi;

            for (int i = 0; i < sutunSayisi; i++)
            {
                Rectangle hucre = new Rectangle(solBosluk + (i * sutunGenislik), ustBosluk, sutunGenislik, satirYukseklik);
                g.FillRectangle(Brushes.LightGray, hucre);
                g.DrawRectangle(Pens.Black, hucre);
                g.DrawString(dgvDokum.Columns[i].HeaderText, tabloBaslikFont, Brushes.Black, hucre.X + 5, hucre.Y + 6);
            }

            ustBosluk += satirYukseklik;

            while (yazdirilanSatirIndex < dgvDokum.Rows.Count)
            {
                if (ustBosluk + satirYukseklik > e.MarginBounds.Bottom)
                {
                    e.HasMorePages = true;
                    return;
                }

                DataGridViewRow row = dgvDokum.Rows[yazdirilanSatirIndex];
                for (int i = 0; i < sutunSayisi; i++)
                {
                    Rectangle hucre = new Rectangle(solBosluk + (i * sutunGenislik), ustBosluk, sutunGenislik, satirYukseklik);
                    g.DrawRectangle(Pens.Black, hucre);
                    string deger = row.Cells[i].Value?.ToString() ?? "";
                    g.DrawString(deger, icerikFont, Brushes.Black, hucre.X + 5, hucre.Y + 6);
                }

                ustBosluk += satirYukseklik;
                yazdirilanSatirIndex++;
            }

            e.HasMorePages = false;
            yazdirilanSatirIndex = 0;
        }
    }
}
