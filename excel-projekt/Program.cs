using ClosedXML.Excel;
using System.Data;
using Foprogram;
//using excel_projekt;

namespace Foprogram
{
    class Program
    {
        static void Main()
        {
            Console.WriteLine("-----------\nÜdvözöllek!\n-----------\n");
            Console.Write("Az olvasandó fájl teljes neve: ");
            string fajlnev = Console.ReadLine();

            Console.WriteLine("A gép gondolkodik...");

            var orak = new List<Ora>();
            using var wb = new XLWorkbook($"{fajlnev}");
            using var kimenet = new XLWorkbook();
            var lap = kimenet.Worksheets.Add("BR");

            foreach (var sor in wb.Worksheet(1).RowsUsed().Skip(1))
            {
                Ora ora = new Ora
                {
                    Datum = sor.Cell(1).GetDateTime(),  // A oszlop
                    Nev = sor.Cell(5).GetString(),   // E oszlop
                    Osztaly = sor.Cell(8).GetString(), // H oszlop
                    Tantargy = sor.Cell(9).GetString() // I oszlop
                };
                
                if (sor.Cell(11).GetString() == "Megtartott óra")
                {
                    orak.Add(ora);
                }
            }
            Console.WriteLine("\nSikeres beolvasás!\n");
            Console.Write("Egy kiválasztott tanár teljes neve: ");
            string tanarnev = Console.ReadLine();

            if (!orak.Any(o => o.Nev == tanarnev))
            {
                Console.WriteLine("\nIlyen név nem található!\n");
                return;
            }

            Console.Write("Óradíj (Ft/óra): ");
            if (!int.TryParse(Console.ReadLine(), out int oradij) || oradij < 0)
            {
                Console.WriteLine("\nÉrvénytelen óradíj!\n");
                return;
            }

            var tanarOrai = orak.Where(o => o.Nev == tanarnev).ToList();
            
            var elsoOra = tanarOrai[0].Datum;
            var hu = new System.Globalization.CultureInfo("hu-HU");
            string honap = elsoOra.ToString("MMMM", hu);            
            string rovid = honap.Substring(0, 3).ToUpper() + ".";   

  

            // Kimeneti fájl kinézete föntről lefelé

            lap.Range("B1:E1").Merge();
            lap.Cell("B1").Value = "Szegedi SZC Vasvári Pál Gazdasági és Informatikai Technikum\r\n*  6722 Szeged, Gutenberg u. 11.      : e-mail: info@vasvari.org\r\n(  62/ 425-322; 426-202; 420-181      OM azonosító: 203052/010";
            lap.Cell("B1").Style.Alignment.WrapText = true;
            lap.Range("A2:E2").Merge();
            lap.Cell("A2").Value = $"A {elsoOra.Year}. {honap} hónap során\na felnőttek oktatásában\nmegtartott tanítási órák kimutatása";
 
            lap.Cell("A2").Style.Alignment.WrapText = true;

            lap.Cell("A4").Value = "Név:";
            
            // fejléc
            lap.Range("A6:A7").Merge();
            lap.Cell("A6").Value = "Oktató neve";
            lap.Range("B6:B7").Merge();
            lap.Cell("B6").Value = "Osztály\n és csoport";
            lap.Range("C6:C7").Merge();
            lap.Cell("C6").Value = "Tantárgy (téma)";
            lap.Cell("D6").Value = rovid;
            lap.Cell("D7").Value = "ellátott órák száma";
            lap.Range("E6:E7").Merge();
            lap.Cell("E6").Value = "Időpontja";

            var fejlec = lap.Range("A6:E7");
            fejlec.Style.Fill.BackgroundColor = XLColor.FromHtml("#F09876");
            fejlec.Style.Font.Bold = true;
            fejlec.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            fejlec.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            fejlec.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            fejlec.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            // tartalom

            int kSor = 8;

            lap.Cell("B4").Value = tanarnev.ToUpper();

            foreach (var osztaly in tanarOrai.GroupBy(o => o.Osztaly))
            {
                foreach (var targy in osztaly.GroupBy(o => o.Tantargy))
                {
                    List<string> idopont = new();

                    foreach (var nap in targy.GroupBy(o => o.Datum.Date))
                    {
                        idopont.Add($"{nap.Key:yyyy.MM.dd} {nap.Count()} óra");
                    }

                    lap.Cell($"B{kSor}").Value = osztaly.Key;
                    lap.Cell($"C{kSor}").Value = targy.Key;
                    lap.Cell($"D{kSor}").Value = targy.Count();
                    lap.Cell($"E{kSor}").Value = string.Join("\n", idopont);
                    lap.Cell($"E{kSor}").Style.Alignment.WrapText = true;

                    lap.Row(kSor).Height = Math.Min(Math.Max(idopont.Count * 17, 35), 409);

                    kSor++;
                }
            }

            if (kSor - 1 > 8)
            {
                lap.Range($"A8:A{kSor - 1}").Merge();
            }
            lap.Cell("A8").Value = tanarnev;

            // összegzés
            lap.Range($"A{kSor}:C{kSor}").Merge();
            lap.Cell($"A{kSor}").Value = "Összesen";
            lap.Cell($"D{kSor}").FormulaA1 = $"SUM(D8:D{kSor - 1})";

            lap.Range($"A{kSor + 1}:C{kSor + 1}").Merge();
            lap.Cell($"A{kSor + 1}").Value = $"Kifizetendő bruttó összeg (összes óra * {oradij} Ft/óra)";
            lap.Cell($"D{kSor + 1}").FormulaA1 = $"=D{kSor}*{oradij}";
            lap.Cell($"D{kSor + 1}").Style.NumberFormat.Format = "#,##0\" Ft\"";

            int alairasSor = kSor + 8; // a mintában a táblázat vége 12, az aláírás 19–20. sor környékén van
            lap.Range($"D{alairasSor}:E{alairasSor}").Merge();
            lap.Cell($"D{alairasSor}").Value = "név";
            lap.Cell($"D{alairasSor}").Style.Border.TopBorder = XLBorderStyleValues.Thin;
            lap.Cell($"E{alairasSor}").Style.Border.TopBorder = XLBorderStyleValues.Thin;

            lap.Range($"D{alairasSor + 1}:E{alairasSor + 1}").Merge();
            lap.Cell($"D{alairasSor + 1}").Value = "igazgató";

            lap.Cell($"D{alairasSor}").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            lap.Cell($"D{alairasSor + 1}").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            kimenet.SaveAs($"Elszamololap_{tanarnev.Replace(" ","_")}.xlsx");
            Console.WriteLine($"\nA fájlt elmentettük Elszamololap_{tanarnev.Replace(" ","_")}.xlsx néven, a programot bezárhatja.\n");
        }

    }
    class Ora
    {
        public DateTime Datum { get; set; }
        public string Nev { get; set; } = "";
        public string Osztaly { get; set; } = "";
        public string Tantargy { get; set; } = "";
    }
}