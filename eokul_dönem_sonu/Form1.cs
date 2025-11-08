using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using System.Linq;
using System.Reflection.Emit;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using Label = System.Windows.Forms.Label;
using TextBox = System.Windows.Forms.TextBox;

namespace eokul_dönem_sonu
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }
        OleDbConnection baglanti = new OleDbConnection("Provider=Microsoft.Jet.OLEDB.4.0;Data source=eokuldönemsonu.mdb");
        private void Form1_Load(object sender, EventArgs e)
        {
            textBox1.Enabled = false;
            textBox4.Enabled = false;
            textBox7.Enabled = false;
            textBox10.Enabled = false;
            textBox13.Enabled = false;
            textBox16.Enabled = false;
            textBox19.Enabled = false;
            textBox22.Enabled = false;
            textBox25.Enabled = false;
            textBox28.Enabled = false;
            textBox2.Enabled = false;
            textBox5.Enabled = false;
            textBox8.Enabled = false;
            textBox11.Enabled = false;
            textBox14.Enabled = false;
            textBox17.Enabled = false;
            textBox20.Enabled = false;
            textBox23.Enabled = false;
            textBox26.Enabled = false;
            textBox29.Enabled = false;
            textBox3.Enabled = false;
            textBox6.Enabled = false;
            textBox9.Enabled = false;
            textBox12.Enabled = false;
            textBox15.Enabled = false;
            textBox18.Enabled = false;
            textBox21.Enabled = false;
            textBox24.Enabled = false;
            textBox27.Enabled = false;
            textBox30.Enabled = false;
            textBox60.Enabled = false;
            textBox57.Enabled = false;
            textBox54.Enabled = false;
            textBox51.Enabled = false;
            textBox48.Enabled = false;
            textBox45.Enabled = false;
            textBox42.Enabled = false;
            textBox39.Enabled = false;
            textBox36.Enabled = false;
            textBox33.Enabled = false;
            textBox59.Enabled = false;
            textBox56.Enabled = false;
            textBox53.Enabled = false;
            textBox50.Enabled = false;
            textBox47.Enabled = false;
            textBox44.Enabled = false;
            textBox41.Enabled = false;
            textBox38.Enabled = false;
            textBox35.Enabled = false;
            textBox32.Enabled = false;
            textBox58.Enabled = false;
            textBox55.Enabled = false;
            textBox52.Enabled = false;
            textBox49.Enabled = false;
            textBox46.Enabled = false;
            textBox43.Enabled = false;
            textBox40.Enabled = false;
            textBox37.Enabled = false;
            textBox34.Enabled = false;
            textBox31.Enabled = false;
            textBox70.Enabled = false;
            textBox69.Enabled = false;
            textBox68.Enabled = false;
            textBox67.Enabled = false;
            textBox66.Enabled = false;
            textBox65.Enabled = false;
            textBox64.Enabled = false;
            textBox63.Enabled = false;
            textBox62.Enabled = false;
            textBox61.Enabled = false;



            List<string> adlar = new List<string>();
            List<string> soyadlar = new List<string>();

            string baglantiYolu = @"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + Application.StartupPath.Replace("\\bin\\Debug", "") + "\\eokuldönemsonu.mdb";
            OleDbConnection baglanti = new OleDbConnection(baglantiYolu);
            OleDbCommand komut = new OleDbCommand("SELECT Ad, Soyad FROM Tablo1", baglanti);

            try
            {
                baglanti.Open();
                OleDbDataReader oku = komut.ExecuteReader();
                while (oku.Read())
                {
                    adlar.Add(oku["Ad"].ToString());
                    soyadlar.Add(oku["Soyad"].ToString());
                }
                oku.Close();
                baglanti.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
            }

            
            Label[] adLabel ={ labelAd1, labelAd2, labelAd3, labelAd4, labelAd5,
                                labelAd6, labelAd7, labelAd8, labelAd9, labelAd10 };

            Label[] soyadLabel = { labelSoyad1, labelSoyad2, labelSoyad3, labelSoyad4, labelSoyad5,
                                   labelSoyad6, labelSoyad7, labelSoyad8, labelSoyad9, labelSoyad10 };

            
            for (int i = 0; i < adlar.Count && i < adLabel.Length; i++)
            {
                adLabel[i].Text = adlar[i];
                soyadLabel[i].Text = soyadlar[i];
            }
            List<string> yazılılar1 = new List<string>();


            
            OleDbCommand komut2 = new OleDbCommand("SELECT sınav1 FROM Tablo1", baglanti);

            try
            {
                baglanti.Open();
                OleDbDataReader oku = komut2.ExecuteReader();
                while (oku.Read())
                {
                    yazılılar1.Add(oku["sınav1"].ToString());

                }
                oku.Close();
                baglanti.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
            }


            TextBox[] yazılı1 = { textBox1, textBox4, textBox7 ,textBox10,textBox13,textBox16,textBox19,textBox22,textBox25,textBox28};



            for (int i = 0; i < yazılılar1.Count && i < yazılı1.Length; i++)
            {
                yazılı1[i].Text = yazılılar1[i];

            }
            List<string> yazılılar2 = new List<string>();




            
            OleDbCommand komut3 = new OleDbCommand("SELECT sınav2 FROM Tablo1", baglanti);

            try
            {
                baglanti.Open();
                OleDbDataReader oku = komut3.ExecuteReader();                                                                        

                while (oku.Read())
                {
                    yazılılar2.Add(oku["sınav2"].ToString());


                }
                oku.Close();
                baglanti.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
            }


            TextBox[] yazılı2 = { textBox2, textBox5, textBox8,textBox11,textBox14,textBox17,textBox20,textBox23,textBox26,textBox29 };



            for (int i = 0; i < yazılılar2.Count && i < yazılı2.Length; i++)
            {
                yazılı2[i].Text = yazılılar2[i];

            }
            List<string> yazılılar3 = new List<string>();




            
            OleDbCommand komut4 = new OleDbCommand("SELECT sınav3 FROM Tablo1", baglanti);

            try
            {
                baglanti.Open();
                OleDbDataReader oku = komut4.ExecuteReader();
                while (oku.Read())
                {
                    yazılılar3.Add(oku["sınav3"].ToString());


                }
                oku.Close();
                baglanti.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
            }


            TextBox[] yazılı3 = { textBox3, textBox6, textBox9,textBox12,textBox15,textBox18,textBox21,textBox24,textBox27,textBox30};



            for (int i = 0; i < yazılılar3.Count && i < yazılı3.Length; i++)
            {
                yazılı3[i].Text = yazılılar3[i];

            }
            List<string> sözlüler1 = new List<string>();




            
            OleDbCommand komut5 = new OleDbCommand("SELECT sözlü1 FROM Tablo1", baglanti);

            try
            {
                baglanti.Open();
                OleDbDataReader oku = komut5.ExecuteReader();
                while (oku.Read())
                {
                    sözlüler1.Add(oku["sözlü1"].ToString());


                }
                oku.Close();
                baglanti.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
            }


            TextBox[] sözlü1 = { textBox60, textBox57, textBox54,textBox51,textBox48,textBox45,textBox42,textBox39,textBox36, textBox33 };



            for (int i = 0; i < sözlüler1.Count && i < sözlü1.Length; i++)
            {
                sözlü1[i].Text = sözlüler1[i];

            }
            List<string> sözlüler2 = new List<string>();




            
            OleDbCommand komut6 = new OleDbCommand("SELECT sözlü2 FROM Tablo1", baglanti);

            try
            {
                baglanti.Open();
                OleDbDataReader oku = komut6.ExecuteReader();
                while (oku.Read())
                {
                    sözlüler2.Add(oku["sözlü2"].ToString());


                }
                oku.Close();
                baglanti.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
            }


            TextBox[] sözlü2 = { textBox59, textBox56, textBox53,textBox50,textBox47,textBox44,textBox41,textBox38,textBox35,textBox32 };



            for (int i = 0; i < sözlüler2.Count && i < sözlü2.Length; i++)
            {
                sözlü2[i].Text = sözlüler2[i];

            }
            List<string> sözlüler3 = new List<string>();




            

            OleDbCommand komut7 = new OleDbCommand("SELECT sözlü3 FROM Tablo1", baglanti);

            try
            {
                baglanti.Open();
                OleDbDataReader oku = komut7.ExecuteReader();
                while (oku.Read())
                {
                    sözlüler3.Add(oku["sözlü3"].ToString());


                }
                oku.Close();
                baglanti.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
            }


            TextBox[] sözlü3 = { textBox58, textBox55, textBox52, textBox49, textBox46, textBox43,textBox40,textBox37,textBox34,textBox31 };


            for (int i = 0; i < sözlüler3.Count && i < sözlü3.Length; i++)
            {
                sözlü3[i].Text = sözlüler3[i];

            }
            List<string> projeler = new List<string>();




            
            OleDbCommand komut8 = new OleDbCommand("SELECT proje1 FROM Tablo1", baglanti);

            try
            {
                baglanti.Open();
                OleDbDataReader oku = komut8.ExecuteReader();
                while (oku.Read())
                {
                    projeler.Add(oku["proje1"].ToString());


                }
                oku.Close();
                baglanti.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
            }


            TextBox[] proje1 = { textBox70, textBox69, textBox68,textBox67,textBox66,textBox65,textBox64,textBox63,textBox62,textBox61};

            for (int i = 0; i < projeler.Count && i < proje1.Length; i++)
            {
                proje1[i].Text = projeler[i];

            }

        }
        private void label13_Click(object sender, EventArgs e)  
        {
          
        }

       

        private void label15_Click(object sender, EventArgs e)
        {

        }

        private void label16_Click(object sender, EventArgs e)
        {

        }

        private void button8_Click(object sender, EventArgs e)
        {
            // Öğrenci notlarını ve ortalamalarını tutmak için listeleri atadım 
            List<int[]> notlar = new List<int[]>();
            List<int> ortalamalar = new List<int>();

            // Veritabanından tüm öğrencilerin notlarını çekmek için komut
            OleDbCommand komut = new OleDbCommand("SELECT ID, sınav1, sınav2, sınav3, sözlü1, sözlü2, sözlü3, proje1 FROM Tablo1", baglanti);

            try
            {
                baglanti.Open();
                OleDbDataReader oku = komut.ExecuteReader();

                while (oku.Read())
                {
                    // Her öğrencinin notlarını bir diziye eklemek için
                    int[] ogrenciNotlari = new int[7];
                    ogrenciNotlari[0] = Convert.ToInt32(oku["sınav1"]);
                    ogrenciNotlari[1] = Convert.ToInt32(oku["sınav2"]);
                    ogrenciNotlari[2] = Convert.ToInt32(oku["sınav3"]);
                    ogrenciNotlari[3] = Convert.ToInt32(oku["sözlü1"]);
                    ogrenciNotlari[4] = Convert.ToInt32(oku["sözlü2"]);
                    ogrenciNotlari[5] = Convert.ToInt32(oku["sözlü3"]);
                    ogrenciNotlari[6] = Convert.ToInt32(oku["proje1"]);

                    notlar.Add(ogrenciNotlari);

                    // Ortalama hesapla ve listeye ekleme
                    int toplam = ogrenciNotlari.Sum();
                    int ortalama = toplam / ogrenciNotlari.Length;
                    ortalamalar.Add(ortalama);
                }

                oku.Close();
                baglanti.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
                baglanti.Close();
                return;
            }

            // Ortalamaları ilgili TextBox'lara yazdır
            TextBox[] ortalamaTextBoxlar = { textBox80, textBox79, textBox78, textBox77, textBox76, textBox75, textBox74, textBox73, textBox72, textBox71 };

            for (int i = 0; i < ortalamalar.Count && i < ortalamaTextBoxlar.Length; i++)
            {
                ortalamaTextBoxlar[i].Text = ortalamalar[i].ToString();
            }

            // Veritabanını güncelle
            try
            {
                baglanti.Open();
                for (int i = 0; i < ortalamalar.Count; i++)
                {
                    // Geçersiz değerleri kontrol et
                   if (ortalamalar[i] == null || ortalamalar[i] < 0 || i + 1 <= 0) 
                    {
                        MessageBox.Show($"Geçersiz değerler tespit edildi:\nÖğrenci Sırası: {i + 1}\nOrtalama: {ortalamalar[i]}\nID: {i + 1}", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    OleDbCommand guncelleKomut = new OleDbCommand("UPDATE Tablo1 SET ort=@p10 WHERE id=@p0", baglanti);

                    // Parametreleri ekle
                    guncelleKomut.Parameters.AddWithValue("@p10", ortalamalar[i]); // Ortalama değeri
                    guncelleKomut.Parameters.AddWithValue("@p0", i + 1); // ID sütununa göre güncelleme

                    // Sorguyu çalıştır
                    guncelleKomut.ExecuteNonQuery();
                }
                baglanti.Close();
                MessageBox.Show("Tüm ortalamalar hesaplandı ve kaydedildi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata: " + ex.Message);
                baglanti.Close();
            }

        }

        private void button1_Click(object sender, EventArgs e)
        {
            textBox1.Enabled = true;
            textBox4.Enabled = true;
            textBox7.Enabled = true;
            textBox10.Enabled = true;
            textBox13.Enabled = true;
            textBox16.Enabled = true;
            textBox19.Enabled = true;
            textBox22.Enabled = true;
            textBox25.Enabled = true;
            textBox28.Enabled = true;



        }

        private void button2_Click(object sender, EventArgs e)
        {
            textBox2.Enabled = true;
            textBox5.Enabled = true;
            textBox8.Enabled = true;
            textBox11.Enabled = true;
            textBox14.Enabled = true;
            textBox17.Enabled = true;
            textBox20.Enabled = true;
            textBox23.Enabled = true;
            textBox26.Enabled = true;
            textBox29.Enabled = true;
        }


        private void button3_Click(object sender, EventArgs e)
        {
            textBox3.Enabled = true;
            textBox6.Enabled = true;
            textBox9.Enabled = true;
            textBox12.Enabled = true;
            textBox15.Enabled = true;
            textBox18.Enabled = true;
            textBox21.Enabled = true;
            textBox24.Enabled = true;
            textBox27.Enabled = true;
            textBox30.Enabled = true;
        }


        private void button4_Click(object sender, EventArgs e)
        {
            textBox60.Enabled = true;
            textBox57.Enabled = true;
            textBox54.Enabled = true;
            textBox51.Enabled = true;
            textBox48.Enabled = true;
            textBox45.Enabled = true;
            textBox42.Enabled = true;
            textBox39.Enabled = true;
            textBox36.Enabled = true;
            textBox33.Enabled = true;

        }

        private void button5_Click(object sender, EventArgs e)
        {
            textBox59.Enabled = true;
            textBox56.Enabled = true;
            textBox53.Enabled = true;
            textBox50.Enabled = true;
            textBox47.Enabled = true;
            textBox44.Enabled = true;
            textBox41.Enabled = true;
            textBox38.Enabled = true;
            textBox35.Enabled = true;
            textBox32.Enabled = true;

        }

        private void button6_Click(object sender, EventArgs e)
        {
            textBox58.Enabled = true;
            textBox55.Enabled = true;
            textBox52.Enabled = true;
            textBox49.Enabled = true;
            textBox46.Enabled = true;
            textBox43.Enabled = true;
            textBox40.Enabled = true;
            textBox37.Enabled = true;
            textBox34.Enabled = true;
            textBox31.Enabled = true;

        }

        private void button7_Click(object sender, EventArgs e)
        {
            textBox70.Enabled = true;
            textBox69.Enabled = true;
            textBox68.Enabled = true;
            textBox67.Enabled = true;
            textBox66.Enabled = true;
            textBox65.Enabled = true;
            textBox64.Enabled = true;
            textBox63.Enabled = true;
            textBox62.Enabled = true;
            textBox61.Enabled = true;
        }
    }
}
