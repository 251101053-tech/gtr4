using System;
using System.Data;
using System.Data.SQLite;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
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

        MaterialButton btnDilTR, btnDilEN;

        MaterialTabSelector tabSelector;
        MaterialTabControl tabControl;
        TabPage tabOgrenci, tabDers, tabKayit, tabDokum;

        MaterialTextBox2 txtOgrNo, txtOgrAd, txtOgrBolum;
        MaterialButton btnOgrEkle, btnOgrGuncelle, btnOgrSil;
        DataGridView dgvOgrenciler;

        MaterialTextBox2 txtDersKodu, txtDersAdi, txtDersKredi;
        MaterialButton btnDersEkle, btnDersGuncelle, btnDersSil;
        DataGridView dgvDersler;

        MaterialComboBox cmbKayitOgrenci, cmbKayitDers;
        MaterialButton btnDersKaydet, btnKayitSil;
        DataGridView dgvKayitlar;

        MaterialComboBox cmbDokumTuru, cmbDokumOgrenciSec;
        MaterialButton btnDokumAl, btnYazdir;
        DataGridView dgvDokum;

        PrintDocument printDocument;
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
            this.Size = new Size(1000, 650);
            this.StartPosition = FormStartPosition.CenterScreen;

            var skinManager = MaterialSkinManager.Instance;
            skinManager.AddFormToManage(this);
            skinManager.Theme = MaterialSkinManager.Themes.LIGHT;
            skinManager.ColorScheme = new ColorScheme(
                Primary.Indigo600, Primary.Indigo800,
                Primary.Indigo200, Accent.Pink200,
                TextShade.WHITE
            );

            // ÜST DİL DEĞİŞTİRME PANELİ (SAĞ ÜST)
            Panel pnlDil = new Panel
            {
                Dock = DockStyle.Top,
                Height = 42,
                BackColor = Color.FromArgb(48, 63, 159)
            };

            btnDilEN = new MaterialButton
            {
                Text = "ENGLISH",
                Location = new Point(880, 4),
                Width = 95,
                Type = MaterialButton.MaterialButtonType.Contained
            };
            btnDilTR = new MaterialButton
            {
                Text = "TÜRKÇE",
                Location = new Point(780, 4),
                Width = 95,
                Type = MaterialButton.MaterialButtonType.Contained
            };

            btnDilTR.Click += (s, e) => DiliUygula("TR");
            btnDilEN.Click += (s, e) => DiliUygula("EN");

            pnlDil.Controls.Add(btnDilTR);
            pnlDil.Controls.Add(btnDilEN);

            tabControl = new MaterialTabControl { Dock = DockStyle.Fill };
            tabOgrenci = new TabPage();
            tabDers = new TabPage();
            tabKayit = new TabPage();
            tabDokum = new TabPage();

            tabControl.TabPages.AddRange(new[] { tabOgrenci, tabDers, tabKayit, tabDokum });

            tabSelector = new MaterialTabSelector
            {
                BaseTabControl = tabControl,
                Dock = DockStyle.Top,
                Height = 48
            };

            this.Controls.Add(tabControl);
            this.Controls.Add(tabSelector);
            this.Controls.Add(pnlDil);

            // 1. SEKME: ÖĞRENCİ İŞLEMLERİ
            txtOgrNo = new MaterialTextBox2 { Location = new Point(20, 20), Width = 250 };
            txtOgrAd = new MaterialTextBox2 { Location = new Point(20, 85), Width = 250 };
            txtOgrBolum = new MaterialTextBox2 { Location = new Point(20, 150), Width = 250 };

            btnOgrEkle = new MaterialButton { Location = new Point(20, 220), Width = 80 };
            btnOgrGuncelle = new MaterialButton { Location = new Point(105, 220), Width = 90 };
            btnOgrSil = new MaterialButton { Location = new Point(200, 220), Width = 70 };

            dgvOgrenciler = TabloStiliOlustur(new Point(300, 20), new Size(650, 440));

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

            tabOgrenci.Controls.AddRange(new Control[] { txtOgrNo, txtOgrAd, txtOgrBolum, btnOgrEkle, btnOgrGuncelle, btnOgrSil, dgvOgrenciler });

            // 2. SEKME: DERS İŞLEMLERİ
            txtDersKodu = new MaterialTextBox2 { Location = new Point(20, 20), Width = 250 };
            txtDersAdi = new MaterialTextBox2 { Location = new Point(20, 85), Width = 250 };
            txtDersKredi = new MaterialTextBox2 { Location = new Point(20, 150), Width = 250 };

            btnDersEkle = new MaterialButton { Location = new Point(20, 220), Width = 80 };
            btnDersGuncelle = new MaterialButton { Location = new Point(105, 220), Width = 90 };
            btnDersSil = new MaterialButton { Location = new Point(200, 220), Width = 70 };

            dgvDersler = TabloStiliOlustur(new Point(300, 20), new Size(650, 440));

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

            tabDers.Controls.AddRange(new Control[] { txtDersKodu, txtDersAdi, txtDersKredi, btnDersEkle, btnDersGuncelle, btnDersSil, dgvDersler });

            // 3. SEKME: DERS KAYDI
            cmbKayitOgrenci = new MaterialComboBox { Location = new Point(20, 20), Width = 260 };
            cmbKayitDers = new MaterialComboBox { Location = new Point(20, 90), Width = 260 };
            btnDersKaydet = new MaterialButton { Location = new Point(20, 160), Width = 260 };
            btnKayitSil = new MaterialButton { Location = new Point(20, 215), Width = 260 };

            dgvKayitlar = TabloStiliOlustur(new Point(300, 20), new Size(650, 440));

            btnDersKaydet.Click += BtnDersKaydet_Click;
            btnKayitSil.Click += BtnKayitSil_Click;

            tabKayit.Controls.AddRange(new Control[] { cmbKayitOgrenci, cmbKayitDers, btnDersKaydet, btnKayitSil, dgvKayitlar });

            // 4. SEKME: DÖKÜMLER VE YAZDIRMA
            cmbDokumTuru = new MaterialComboBox { Location = new Point(20, 20), Width = 250 };
            cmbDokumOgrenciSec = new MaterialComboBox { Location = new Point(285, 20), Width = 250, Enabled = false };
            btnDokumAl = new MaterialButton { Location = new Point(550, 25), Width = 175 };
            btnYazdir = new MaterialButton { Location = new Point(740, 25), Width = 150 };

            dgvDokum = TabloStiliOlustur(new Point(20, 95), new Size(930, 365));

            cmbDokumTuru.SelectedIndexChanged += (s, e) =>
            {
                cmbDokumOgrenciSec.Enabled = (cmbDokumTuru.SelectedIndex == 1);
            };
            btnDokumAl.Click += BtnDokumAl_Click;
            btnYazdir.Click += BtnYazdir_Click;

            printDocument = new PrintDocument();
            printDocument.PrintPage += PrintDocument_PrintPage;
            printPreviewDialog = new PrintPreviewDialog
            {
                Document = printDocument,
                Width = 900,
                Height = 700
            };

            tabDokum.Controls.AddRange(new Control[] { cmbDokumTuru, cmbDokumOgrenciSec, btnDokumAl, btnYazdir, dgvDokum });
        }

        private void DiliUygula(string dil)
        {
            aktifDil = dil;
            bool tr = (dil == "TR");

            this.Text = tr ? "OBS - Öğrenci Bilgi Sistemi v1.0" : "SIS - Student Information System v1.0";

            // Sekme Başlıkları
            tabOgrenci.Text = tr ? "Öğrenci İşlemleri" : "Student Operations";
            tabDers.Text = tr ? "Ders İşlemleri" : "Course Operations";
            tabKayit.Text = tr ? "Ders Kaydı" : "Course Enrollment";
            tabDokum.Text = tr ? "Dökümler" : "Reports";
            tabSelector.Invalidate();

            // 1. Sekme: Öğrenci
            txtOgrNo.Hint = tr ? "Öğrenci No" : "Student ID";
            txtOgrAd.Hint = tr ? "Adı Soyadı" : "Full Name";
            txtOgrBolum.Hint = tr ? "Bölümü" : "Department";
            btnOgrEkle.Text = tr ? "EKLE" : "ADD";
            btnOgrGuncelle.Text = tr ? "DÜZENLE" : "EDIT";
            btnOgrSil.Text = tr ? "SİL" : "DELETE";

            // 2. Sekme: Ders
            txtDersKodu.Hint = tr ? "Ders Kodu (Örn: BİL101)" : "Course Code (e.g. CS101)";
            txtDersAdi.Hint = tr ? "Ders Adı" : "Course Name";
            txtDersKredi.Hint = tr ? "Kredi (Sayı)" : "Credits (Number)";
            btnDersEkle.Text = tr ? "EKLE" : "ADD";
            btnDersGuncelle.Text = tr ? "DÜZENLE" : "EDIT";
            btnDersSil.Text = tr ? "SİL" : "DELETE";

            // 3. Sekme: Kayıt
            cmbKayitOgrenci.Hint = tr ? "Öğrenci Seçin" : "Select Student";
            cmbKayitDers.Hint = tr ? "Ders Seçin" : "Select Course";
            btnDersKaydet.Text = tr ? "DERSİ ÖĞRENCİYE ATA" : "ASSIGN COURSE TO STUDENT";
            btnKayitSil.Text = tr ? "SEÇİLİ KAYDI SİL" : "DELETE SELECTED RECORD";

            // 4. Sekme: Dökümler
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
            cmbDokumOgrenciSec.Hint = tr ? "Öğrenci Seçin (2. Seçenek İçin)" : "Select Student (For Option 2)";
            btnDokumAl.Text = tr ? "DÖKÜMÜ GETİR" : "GENERATE REPORT";
            btnYazdir.Text = tr ? "YAZDIR" : "PRINT";

            // Tablo sütun başlıklarını ve döküm tablosunu güncelle
            TabloBasliklariniGuncelle();
            if (dgvDokum.DataSource != null)
                BtnDokumAl_Click(null, null);

            this.Refresh();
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
                var dtOgr = new DataTable();
                daOgr.Fill(dtOgr);
                dgvOgrenciler.DataSource = dtOgr;

                cmbKayitOgrenci.DataSource = dtOgr.Copy();
                cmbKayitOgrenci.DisplayMember = "AdSoyad";
                cmbKayitOgrenci.ValueMember = "Id";

                cmbDokumOgrenciSec.DataSource = dtOgr.Copy();
                cmbDokumOgrenciSec.DisplayMember = "AdSoyad";
                cmbDokumOgrenciSec.ValueMember = "Id";

                var daDers = new SQLiteDataAdapter("SELECT * FROM Dersler", baglanti);
                var dtDers = new DataTable();
                daDers.Fill(dtDers);
                dgvDersler.DataSource = dtDers;

                cmbKayitDers.DataSource = dtDers.Copy();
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
            printPreviewDialog.ShowDialog();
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

            // 1. Rapor Başlığı ve Tarih
            string raporBaslik = cmbDokumTuru.Text;
            g.DrawString(raporBaslik, baslikFont, Brushes.Black, solBosluk, ustBosluk);

            string tarihMetni = (tr ? "Tarih: " : "Date: ") + DateTime.Now.ToString("dd.MM.yyyy HH:mm");
            g.DrawString(tarihMetni, altBaslikFont, Brushes.Gray, solBosluk, ustBosluk + 28);

            ustBosluk += 65;

            // 2. Tablo Sütun Genişlikleri (Eşit Dağıtılmış)
            int sutunSayisi = dgvDokum.Columns.Count;
            int sutunGenislik = (e.PageBounds.Width - (solBosluk * 2)) / sutunSayisi;

            // 3. Tablo Başlıkları (Header)
            for (int i = 0; i < sutunSayisi; i++)
            {
                Rectangle hucre = new Rectangle(solBosluk + (i * sutunGenislik), ustBosluk, sutunGenislik, satirYukseklik);
                g.FillRectangle(Brushes.LightGray, hucre);
                g.DrawRectangle(Pens.Black, hucre);
                g.DrawString(dgvDokum.Columns[i].HeaderText, tabloBaslikFont, Brushes.Black, hucre.X + 5, hucre.Y + 6);
            }

            ustBosluk += satirYukseklik;

            // 4. Satır Verileri (Çoklu sayfa destekli)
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
