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
            var tanarOrai = orak.Where(o => o.Nev == tanarnev).ToList();
            
            var elsoOra = tanarOrai[0].Datum;
            var hu = new System.Globalization.CultureInfo("hu-HU");
            string honap = elsoOra.ToString("MMMM", hu);            
            string rovid = honap.Substring(0, 3).ToUpper() + ".";   

            lap.Cell("A2").Value = $"A {elsoOra.Year}. {honap} hónap során\na felnőttek oktatásában\nmegtartott tanítási órák kimutatása";
            lap.Cell("D6").Value = rovid;

            // Kimeneti fájl kinézete föntről lefelé

            lap.Range("B1:E1").Merge();
            lap.Cell("B1").Value = "Szegedi SZC Vasvári Pál Gazdasági és Informatikai Technikum\r\n*  6722 Szeged, Gutenberg u. 11.      : e-mail: info@vasvari.org\r\n(  62/ 425-322; 426-202; 420-181      OM azonosító: 203052/010";
            lap.Cell("B1").Style.Alignment.WrapText = true;
            lap.Range("A2:E2").Merge();
            lap.Cell("A2").Value = "A 2026. november hónap során\r\na felnőttek oktatásában\r\nmegtartott tanítási órák kimutatása";
            lap.Cell("A2").Style.Alignment.WrapText = true;

            lap.Cell("A4").Value = "Név:";
            
            // címsor
            lap.Range("A6:A7").Merge();
            lap.Cell("A6").Value = "Oktató neve";
            lap.Range("B6:B7").Merge();
            lap.Cell("B6").Value = "Osztály\n és csoport";
            lap.Range("C6:C7").Merge();
            lap.Cell("C6").Value = "Tantárgy (téma)";
            lap.Cell("D6").Value = "NOV.";
            lap.Cell("D7").Value = "ellátott órák száma";
            lap.Range("E6:E7").Merge();
            lap.Cell("E6").Value = "Időpontja";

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
            lap.Cell($"A{kSor + 1}").Value = "Kifizetendő bruttó összeg (összes óra * xxxx Ft/óra)";
            lap.Cell($"D{kSor + 1}").Value = "számolt összeg";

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

        //public Ora(DateTime Datum, string Nev, string Osztaly, string Tantargy)
        //{
        //    this.Datum = Datum;
        //    this.Nev = Nev;
        //    this.Osztaly = Osztaly;
        //    this.Tantargy = Tantargy;
        //}
    }
}


//string tanar = Console.ReadLine();
//// új munkalap
//var worksheet = wb.Worksheets.Add("Tanár");


//worksheet.Cell("A3").Value = "Név:";
//worksheet.Cell("B3").Value = "Pityi Palkó";

//worksheet.Cell("A5").Value = "Oktató neve";
//worksheet.Cell("B5").Value = "Osztály és csoport";
//worksheet.Cell("C5").Value = "Tantárgy";
//worksheet.Cell("D5").Value = "ellátott órák száma";
//worksheet.Cell("E5").Value = "Időpontja";

//var filename = $"{tanarnev}.xlsx";
//workbook.SaveAs(filename);