using System;
using System.IO;
using Microsoft.Data.Sqlite;
using ClosedXML.Excel;

namespace SatisAnalizSistemi
{
    internal class Program
    {
        static void Main(string[] args)
        {
            string baglantiYolu = "Data Source=SirketVeritabani.db";
            string hamExcelYolu = "HamSatisVerileri.xlsx";
            string raporExcelYolu = "Yonetici_Ozet_Raporu.xlsx";

            OrnekExcelOlustur(hamExcelYolu);

            using (var baglanti = new SqliteConnection(baglantiYolu))
            {
                baglanti.Open();

                string tabloSorgusu = @"
                  CREATE TABLE IF NOT EXISTS Satislar (
                   Id INTEGER PRIMARY KEY AUTOINCREMENT,
                   Tarih TEXT,
                   Sube TEXT,
                   UrunAdi TEXT,
                   Adet INTEGER,
                   BirimFiyat REAL
                );
                DELETE FROM Satislar;";

                using (var komut = new SqliteCommand(tabloSorgusu, baglanti))
                {
                    komut.ExecuteNonQuery();
                }

                Console.WriteLine("1. AŞAMA: Excel verileri temizlenip veritabanına aktarılıyor...");

                using (var workbook = new XLWorkbook(hamExcelYolu))
                {
                    var sayfa = workbook.Worksheet(1);
                    var satirlar = sayfa.RangeUsed().RowsUsed();

                    foreach (var satir in satirlar)
                    {
                        if (satir.RowNumber() == 1) continue;

                        string tarih = satir.Cell(1).GetString().Trim();
                        string sube = satir.Cell(2).GetString().Trim();
                        string urunAdi = satir.Cell(3).GetString().Trim();

                        bool adetGecerli = int.TryParse(satir.Cell(4).GetString(), out int adet);
                        bool fiyatGecerli = double.TryParse(satir.Cell(5).GetString(), out double birimFiyat);

                        if (string.IsNullOrEmpty(urunAdi) || !adetGecerli || adet <= 0 || !fiyatGecerli || birimFiyat <= 0)
                        {
                            continue;
                        }
                        string ekleSorgusu = @"
                          INSERT INTO Satislar (Tarih, Sube, UrunAdi, Adet, BirimFiyat)
                          VALUES (@Tarih, @Sube, @UrunAdi, @Adet, @BirimFiyat);";

                        using (var ekleKomut = new SqliteCommand(ekleSorgusu, baglanti))
                        {
                            ekleKomut.Parameters.AddWithValue("@Tarih", tarih);
                            ekleKomut.Parameters.AddWithValue("@Sube", sube);
                            ekleKomut.Parameters.AddWithValue("@UrunAdi", urunAdi);
                            ekleKomut.Parameters.AddWithValue("@Adet", adet);
                            ekleKomut.Parameters.AddWithValue("@BirimFiyat", birimFiyat);
                            ekleKomut.ExecuteNonQuery();
                        }
                    }
                }
                Console.WriteLine("2. AŞAMA: SQL analiz sorgusu çalıştırılıyor ve Excel raporu üretiliyor...\n");

                string analizSorgusu = @"
                 SELECT
                   Sube,
                   SUM(Adet) AS ToplamAdet,
                   SUM(Adet * BirimFiyat) AS ToplamCiro
                FROM Satislar
                GROUP BY Sube
                ORDER BY ToplamCiro DESC;";

                using (var analizKomut = new SqliteCommand(analizSorgusu, baglanti))
                using (var okuyucu = analizKomut.ExecuteReader())
                using (var raporWb = new XLWorkbook())
                {
                    var raporSayfa = raporWb.Worksheets.Add("Sube Performans Raporu");

                    raporSayfa.Cell(1, 1).Value = "Şube Adı";
                    raporSayfa.Cell(1, 2).Value = "Toplam Satılan Ürün(Adet)";
                    raporSayfa.Cell(1, 3).Value = "Toplam Ciro(TL)";

                    var baslikAlani = raporSayfa.Range("A1:C1");
                    baslikAlani.Style.Font.Bold = true;
                    baslikAlani.Style.Font.FontColor = XLColor.White;
                    baslikAlani.Style.Fill.BackgroundColor = XLColor.DarkBlue;

                    int excelSatir = 2;

                    while (okuyucu.Read())
                    {
                        string sube = okuyucu.GetString(0);
                        int toplamAdet = okuyucu.GetInt32(1);
                        double toplamCiro = okuyucu.GetDouble(2);

                        Console.WriteLine($"Şube: {sube,-10} | Satılan Ürün: {toplamAdet,-5} | Toplam Ciro: {toplamCiro:N2} TL");

                        raporSayfa.Cell(excelSatir, 1).Value = sube;
                        raporSayfa.Cell(excelSatir, 2).Value = toplamAdet;
                        raporSayfa.Cell(excelSatir, 3).Value = toplamCiro;
                        raporSayfa.Cell(excelSatir, 3).Style.NumberFormat.Format = "#,##0.00 ₺";

                        excelSatir++;
                    }

                    raporSayfa.Columns().AdjustToContents();

                    raporWb.SaveAs(raporExcelYolu);
                }
            }
            Console.WriteLine($"\nTEBRİKLER! Rapor başarıyla oluşturuldu: {Path.GetFullPath(raporExcelYolu)}");
            Console.WriteLine("Çıkmak için bir tuşa basın...");
            Console.ReadKey();
        }
        static void OrnekExcelOlustur(string dosyaYolu)
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("SubelerSatis");
                ws.Cell(1, 1).Value = "Tarih";
                ws.Cell(1, 2).Value = "Sube";
                ws.Cell(1, 3).Value = "UrunAdi";
                ws.Cell(1, 4).Value = "Adet";
                ws.Cell(1, 5).Value = "BirimFiyat";

                ws.Cell(2, 1).Value = "2026-12-01"; ws.Cell(2, 2).Value = "Ankara"; ws.Cell(2, 3).Value = "Laptop"; ws.Cell(2, 4).Value = 3; ws.Cell(2, 5).Value = 25000;
                ws.Cell(3, 1).Value = "2026-12-01"; ws.Cell(3, 2).Value = "İstanbul"; ws.Cell(3, 3).Value = "Mouse"; ws.Cell(3, 4).Value = 15; ws.Cell(3, 5).Value = 450;
                ws.Cell(4, 1).Value = "2026-12-02"; ws.Cell(4, 2).Value = "İzmir"; ws.Cell(4, 3).Value = ""; ws.Cell(4, 4).Value = 5; ws.Cell(4, 5).Value = 1200;
                ws.Cell(5, 1).Value = "2026-12-02"; ws.Cell(5, 2).Value = "Ankara"; ws.Cell(5, 3).Value = "Klavye"; ws.Cell(5, 4).Value = -2; ws.Cell(5, 5).Value = 900;
                ws.Cell(6, 1).Value = "2026-12-03"; ws.Cell(6, 2).Value = "İstanbul"; ws.Cell(6, 3).Value = "Laptop"; ws.Cell(6, 4).Value = 2; ws.Cell(6, 5).Value = 25000;
                ws.Cell(7, 1).Value = "2026-12-03"; ws.Cell(7, 2).Value = "Ankara"; ws.Cell(7, 3).Value = "Monitör"; ws.Cell(7, 4).Value = 4; ws.Cell(7, 5).Value = 6500;

                wb.SaveAs(dosyaYolu);
            }
        }
    }
}


                    

           
    

