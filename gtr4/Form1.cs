using System;
using System.Data;
using System.Data.SQLite;
using System.Drawing;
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
        MaterialButton btnDokumAl;
        DataGridView dgvDokum;

        public Form1()
        {
            InitializeComponent();
            ArayuzuOlustur();
            VeritabaniOlustur();
            TumVerileriYenile();
        }

        private void ArayuzuOlustur()
        {
            this.Controls.Clear();
            this.Text = "OBS - Öğrenci Bilgi Sistemi v1.0";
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

            tabControl = new MaterialTabControl { Dock = DockStyle.Fill };
            tabOgrenci = new TabPage("Öğrenci İşlemleri");
            tabDers = new TabPage("Ders İşlemleri");
            tabKayit = new TabPage("Ders Kaydı");
            tabDokum = new TabPage("Dökümler");

            tabControl.TabPages.AddRange(new[] { tabOgrenci, tabDers, tabKayit, tabDokum });

            tabSelector = new MaterialTabSelector
            {
                BaseTabControl = tabControl,
                Dock = DockStyle.Top,
                Height = 48
            };

            this.Controls.Add(tabControl);
            this.Controls.Add(tabSelector);

            // 1. SEKME: ÖĞRENCİ İŞLEMLERİ
            txtOgrNo = new MaterialTextBox2 { Hint = "Öğrenci No", Location = new Point(20, 20), Width = 250 };
            txtOgrAd = new MaterialTextBox2 { Hint = "Adı Soyadı", Location = new Point(20, 85), Width = 250 };
            txtOgrBolum = new MaterialTextBox2 { Hint = "Bölümü", Location = new Point(20, 150), Width = 250 };

            btnOgrEkle = new MaterialButton { Text = "EKLE", Location = new Point(20, 220), Width = 80 };
            btnOgrGuncelle = new MaterialButton { Text = "DÜZENLE", Location = new Point(105, 220), Width = 90 };
            btnOgrSil = new MaterialButton { Text = "SİL", Location = new Point(200, 220), Width = 70 };

            dgvOgrenciler = TabloStiliOlustur(new Point(300, 20), new Size(650, 480));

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
            txtDersKodu = new MaterialTextBox2 { Hint = "Ders Kodu (Örn: BİL101)", Location = new Point(20, 20), Width = 250 };
            txtDersAdi = new MaterialTextBox2 { Hint = "Ders Adı", Location = new Point(20, 85), Width = 250 };
            txtDersKredi = new MaterialTextBox2 { Hint = "Kredi (Sayı)", Location = new Point(20, 150), Width = 250 };

            btnDersEkle = new MaterialButton { Text = "EKLE", Location = new Point(20, 220), Width = 80 };
            btnDersGuncelle = new MaterialButton { Text = "DÜZENLE", Location = new Point(105, 220), Width = 90 };
            btnDersSil = new MaterialButton { Text = "SİL", Location = new Point(200, 220), Width = 70 };

            dgvDersler = TabloStiliOlustur(new Point(300, 20), new Size(650, 480));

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
            cmbKayitOgrenci = new MaterialComboBox { Hint = "Öğrenci Seçin", Location = new Point(20, 20), Width = 260 };
            cmbKayitDers = new MaterialComboBox { Hint = "Ders Seçin", Location = new Point(20, 90), Width = 260 };
            btnDersKaydet = new MaterialButton { Text = "DERSİ ÖĞRENCİYE ATA", Location = new Point(20, 160), Width = 260 };
            btnKayitSil = new MaterialButton { Text = "SEÇİLİ KAYDI SİL", Location = new Point(20, 215), Width = 260 };

            dgvKayitlar = TabloStiliOlustur(new Point(300, 20), new Size(650, 480));

            btnDersKaydet.Click += BtnDersKaydet_Click;
            btnKayitSil.Click += BtnKayitSil_Click;

            tabKayit.Controls.AddRange(new Control[] { cmbKayitOgrenci, cmbKayitDers, btnDersKaydet, btnKayitSil, dgvKayitlar });

            // 4. SEKME: DÖKÜMLER
            cmbDokumTuru = new MaterialComboBox { Hint = "Döküm Türü Seçin", Location = new Point(20, 20), Width = 280 };
            cmbDokumTuru.Items.AddRange(new object[] {
                "1 - Tüm Öğrenci Listesi",
                "2 - Seçili Öğrencinin Aldığı Dersler",
                "3 - Tüm Derslerin Dökümü"
            });
            cmbDokumTuru.SelectedIndex = 0;

            cmbDokumOgrenciSec = new MaterialComboBox { Hint = "Öğrenci Seçin (2. Seçenek İçin)", Location = new Point(320, 20), Width = 280, Enabled = false };
            btnDokumAl = new MaterialButton { Text = "DÖKÜMÜ GETİR", Location = new Point(620, 25), Width = 180 };

            dgvDokum = TabloStiliOlustur(new Point(20, 95), new Size(930, 405));

            cmbDokumTuru.SelectedIndexChanged += (s, e) =>
            {
                cmbDokumOgrenciSec.Enabled = (cmbDokumTuru.SelectedIndex == 1);
            };
            btnDokumAl.Click += BtnDokumAl_Click;

            tabDokum.Controls.AddRange(new Control[] { cmbDokumTuru, cmbDokumOgrenciSec, btnDokumAl, dgvDokum });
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
        }

        private void BtnOgrEkle_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtOgrNo.Text) || string.IsNullOrWhiteSpace(txtOgrAd.Text))
            {
                MaterialMessageBox.Show("Öğrenci No ve Ad Soyad boş bırakılamaz.", "Uyarı");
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
            if (seciliOgrId == 0) { MaterialMessageBox.Show("Listeden öğrenci seçin.", "Uyarı"); return; }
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
            if (seciliOgrId == 0) { MaterialMessageBox.Show("Listeden öğrenci seçin.", "Uyarı"); return; }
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
            if (string.IsNullOrWhiteSpace(txtDersKodu.Text) || string.IsNullOrWhiteSpace(txtDersAdi.Text) || !int.TryParse(txtDersKredi.Text, out int kredi))
            {
                MaterialMessageBox.Show("Ders bilgilerini doğru giriniz (Kredi sayı olmalıdır).", "Uyarı");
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
            if (seciliDersId == 0 || !int.TryParse(txtDersKredi.Text, out int kredi))
            {
                MaterialMessageBox.Show("Listeden ders seçin ve krediyi sayı olarak girin.", "Uyarı");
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
            if (seciliDersId == 0) { MaterialMessageBox.Show("Listeden ders seçin.", "Uyarı"); return; }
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
            if (cmbKayitOgrenci.SelectedValue == null || cmbKayitDers.SelectedValue == null)
            {
                MaterialMessageBox.Show("Önce öğrenci ve ders eklemelisiniz.", "Uyarı");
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
                    MaterialMessageBox.Show("Bu öğrenci bu derse zaten kayıtlı!", "Uyarı");
                    return;
                }

                var cmd = new SQLiteCommand("INSERT INTO DersKayitlari (OgrenciId, DersId) VALUES (@o, @d)", baglanti);
                cmd.Parameters.AddWithValue("@o", ogrId);
                cmd.Parameters.AddWithValue("@d", dersId);
                cmd.ExecuteNonQuery();
            }
            TumVerileriYenile();
            MaterialMessageBox.Show("Ders kaydı tamamlandı.", "Bilgi");
        }

        private void BtnKayitSil_Click(object sender, EventArgs e)
        {
            if (dgvKayitlar.SelectedRows.Count == 0) { MaterialMessageBox.Show("Silinecek kaydı tablodan seçin.", "Uyarı"); return; }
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
            using (var baglanti = new SQLiteConnection(dbYolu))
            {
                string sorgu = "";
                var cmd = new SQLiteCommand(baglanti);

                if (cmbDokumTuru.SelectedIndex == 0)
                {
                    sorgu = "SELECT OgrenciNo AS [Öğrenci No], AdSoyad AS [Adı Soyadı], Bolum AS [Bölüm] FROM Ogrenciler";
                }
                else if (cmbDokumTuru.SelectedIndex == 1)
                {
                    if (cmbDokumOgrenciSec.SelectedValue == null) return;
                    sorgu = @"
                        SELECT o.OgrenciNo AS [Öğrenci No], o.AdSoyad AS [Öğrenci], d.DersKodu AS [Ders Kodu], d.DersAdi AS [Ders Adı], d.Kredi
                        FROM DersKayitlari dk
                        JOIN Ogrenciler o ON dk.OgrenciId = o.Id
                        JOIN Dersler d ON dk.DersId = d.Id
                        WHERE o.Id = @ogrId";
                    cmd.Parameters.AddWithValue("@ogrId", Convert.ToInt32(cmbDokumOgrenciSec.SelectedValue));
                }
                else if (cmbDokumTuru.SelectedIndex == 2)
                {
                    sorgu = "SELECT DersKodu AS [Ders Kodu], DersAdi AS [Ders Adı], Kredi FROM Dersler";
                }

                cmd.CommandText = sorgu;
                var da = new SQLiteDataAdapter(cmd);
                var dt = new DataTable();
                da.Fill(dt);
                dgvDokum.DataSource = dt;
            }
        }
    }
}