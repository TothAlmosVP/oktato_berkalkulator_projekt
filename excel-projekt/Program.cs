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

            var orak = new List<Ora>();
            using var wb = new XLWorkbook($"{fajlnev}");
            var lap = wb.Worksheet(1);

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
            Console.WriteLine("\nA beolvasás megtörtént!\n");
            Console.Write("Egy kiválasztott tanár teljes neve: ");
            string tanarnev = Console.ReadLine();

            foreach (var itt in orak)
            {
                //Console.WriteLine($"{ora.Datum:yyyy.MM.dd} | {ora.Nev} | {ora.Osztaly} | {ora.Tantargy}");
                if (tanarnev == itt.Nev)
                {
                    break;
                }
                else
                {
                    Console.WriteLine("\nIlyen név nem található!\n");
                    break;
                }

            }

            // Kimeneti fájl kinézete föntről lefelé

            lap.Range("B1:E1").Merge();
            lap.Cell("B1").Value = "Szegedi SZC Vasvári Pál Gazdasági és Informatikai Technikum\r\n*  6722 Szeged, Gutenberg u. 11.      : e-mail: info@vasvari.org\r\n(  62/ 425-322; 426-202; 420-181      OM azonosító: 203052/010\t\t\t";
            lap.Range("A2:E2").Merge();
            lap.Cell("A2").Value = "A 2026. november hónap során\r\na felnőttek oktatásában\r\nmegtartott tanítási órák kimutatása \t\t\t\t";

            lap.Cell("A4").Value = "Név:";
            
            // címsor
            lap.Range("A6:A7").Merge();
            lap.Cell("A6").Value = "Oktató neve";
            lap.Range("B6:B7").Merge();
            lap.Cell("B6").Value = "Osztály és csoport";
            lap.Range("C6:C7").Merge();
            lap.Cell("C6").Value = "Tantárgy (téma)";
            lap.Range("D6:D7").Merge();
            lap.Cell("D6").Value = "ellátott órák száma";
            lap.Range("E6:E7").Merge();
            lap.Cell("E6").Value = "Időpontja";

            // tartalom

            var dT = new DataTable();
            dT.Columns.Add("Oktató neve", typeof(string));
            dT.Columns.Add("Osztály és csoport", typeof(string));
            dT.Columns.Add("Tantárgy (téma)", typeof(string));
            dT.Columns.Add("ellátott órák száma", typeof(int));
            dT.Columns.Add("Időpontja", typeof(string));

            var tanarOrai = orak.Where(o => o.Nev == tanarnev).ToList();

            int szam = 8;
            int osztszam = 8;
            List<string> idopont = new();

            if (tanarOrai != null)
            {
                
                lap.Cell("A8").Value = "tanarnev";
                foreach (var osztaly in tanarOrai.GroupBy(o => o.Osztaly))
                {
                    lap.Cell($"B{szam}").Value = osztaly.Key;
                    szam++;

                    Console.WriteLine(osztaly.Key);

                    foreach (var targy in osztaly.GroupBy(o => o.Tantargy))
                    {
                        Console.WriteLine(targy.Key);
                        Console.WriteLine(targy.Count());        // havi óraszám

                        lap.Cell($"C{osztszam}").Value = targy.Key;
                        lap.Cell($"D{osztszam}").Value = targy.Count();

                        osztszam++;

                        foreach (var nap in targy.GroupBy(o => o.Datum.Date))
                        {
                            Console.WriteLine($"{nap.Key:yyyy.MM.dd} {nap.Count()} óra");
                            lap.Cell($"E{osztszam}").Value += $"{nap.Key:yyyy.MM.dd} {nap.Count()} óra\n";
                        }
                    }
                }
                //lap.Range($"A8:A{}").Merge();

                int osszesOra = tanarOrai.Count();
                lap.Cell("B4").Value = $"{tanarnev}";
            }

            //lap.Cell("A8").InsertData(dT);

            //összegzés 
            lap.Range($"A{szam+1}:C{szam+1}").Merge();
            lap.Cell($"A{szam + 1}").Value = "Összesen\t\t";
            lap.Cell($"D{szam + 1}").FormulaA1 = "SUM(D8:D10)";
            lap.Range($"A{szam + 2}:C{szam + 2}").Merge();
            lap.Cell($"A{szam + 2}").Value = $"Kifizetendő bruttó összeg (összes óra * xxxx Ft/óra)\t\t";
            lap.Cell($"D{szam + 2}").Value = "számolt összeg";
        }

        public static void Atir()
        {
            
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
    class Kimenet
    {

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