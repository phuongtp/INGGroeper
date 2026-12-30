using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;
namespace INGGroeper {
 public static class Importer {
  static readonly CultureInfo NL=CultureInfo.GetCultureInfo("nl-NL");
  public static List<Transaction> Load(string path) {
   var rows=Path.GetExtension(path).Equals(".xlsx",StringComparison.OrdinalIgnoreCase)?Excel(path):Csv(path);
   int header=rows.FindIndex(r=>r.Any(c=>c.Trim().Equals("Datum",StringComparison.OrdinalIgnoreCase)) && r.Any(c=>c.Trim()=="Af Bij"));
   if(header<0) throw new Exception("ING-kolomkoppen niet gevonden. Verwacht onder andere Datum en Af Bij.");
   var names=rows[header].Select(x=>x.Trim()).ToList();
   foreach(var n in new[]{"Datum","Naam / Omschrijving","Rekening","Tegenrekening","Code","Af Bij","Bedrag (EUR)","Mutatiesoort","Mededelingen"}) if(!names.Contains(n)) throw new Exception("Kolom ontbreekt: "+n);
   var result=new List<Transaction>();
   for(int i=header+1;i<rows.Count;i++) {
    var row=rows[i]; if(row.All(string.IsNullOrWhiteSpace)) continue;
    Func<string,string> get=n=> {int k=names.IndexOf(n);return k<0||k>=row.Length?"":row[k].Trim();};
    try {
     string direction=get("Af Bij"); if(direction!="Af"&&direction!="Bij") throw new Exception("Af Bij moet Af of Bij zijn.");
     decimal amount=Number(get("Bedrag (EUR)")); if(amount<0) throw new Exception("Bedrag moet positief zijn; Af Bij bepaalt het teken.");
     result.Add(new Transaction{Datum=Date(get("Datum")),Naam=get("Naam / Omschrijving"),Rekening=get("Rekening"),Tegenrekening=get("Tegenrekening"),Code=get("Code"),AfBij=direction,Bedrag=direction=="Af"?-amount:amount,Mutatiesoort=get("Mutatiesoort"),Mededelingen=get("Mededelingen"),Saldo=string.IsNullOrWhiteSpace(get("Saldo na mutatie"))?(decimal?)null:Number(get("Saldo na mutatie")),Tag=get("Tag")});
    } catch(Exception ex) {throw new Exception("Rij "+(i+1)+": "+ex.Message);}
   }
   return result;
  }
  static decimal Number(string s) {return decimal.Parse(s,s.Contains(",")?NumberStyles.Number:NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,s.Contains(",")?NL:CultureInfo.InvariantCulture);}
  static DateTime Date(string s) {DateTime d; if(DateTime.TryParseExact(s,new[]{"yyyyMMdd","dd-MM-yyyy","d-M-yyyy","yyyy-MM-dd","dd/MM/yyyy"},CultureInfo.InvariantCulture,DateTimeStyles.None,out d))return d; double n;if(double.TryParse(s,NumberStyles.Float,CultureInfo.InvariantCulture,out n)&&n>0&&n<2958466)return DateTime.FromOADate(n);throw new Exception("Ongeldige datum: "+s);}
  public static List<string[]> Csv(string path) {
   byte[] bytes=File.ReadAllBytes(path); string text;
   try{text=new UTF8Encoding(false,true).GetString(bytes).TrimStart('\uFEFF');}catch(DecoderFallbackException){text=Encoding.GetEncoding(1252).GetString(bytes);}
   string first=text.Split(new[]{'\r','\n'},StringSplitOptions.RemoveEmptyEntries).FirstOrDefault()??"";
   char separator=first.Count(c=>c==';')>=first.Count(c=>c==',')?';':','; if(first.Count(c=>c=='\t')>first.Count(c=>c==separator))separator='\t';
   var rows=new List<string[]>();var row=new List<string>();var cell=new StringBuilder();bool quoted=false;
   for(int i=0;i<text.Length;i++){char c=text[i];if(c=='"'){if(quoted && i+1<text.Length && text[i+1]=='"'){cell.Append('"');i++;}else quoted=!quoted;}
    else if(c==separator&&!quoted){row.Add(cell.ToString());cell.Clear();}
    else if((c=='\r'||c=='\n')&&!quoted){if(c=='\r'&&i+1<text.Length&&text[i+1]=='\n')i++;row.Add(cell.ToString());rows.Add(row.ToArray());row.Clear();cell.Clear();}else cell.Append(c);
   } if(quoted)throw new Exception("CSV bevat een niet afgesloten aanhalingsteken.");if(cell.Length>0||row.Count>0){row.Add(cell.ToString());rows.Add(row.ToArray());}return rows;
  }
  static XDocument Doc(ZipArchive z,string name) {var e=z.GetEntry(name);if(e==null)throw new Exception("XLSX-onderdeel ontbreekt: "+name);using(var st=e.Open())return XDocument.Load(st);}
  static List<string[]> Excel(string path) {
   using(var z=ZipFile.OpenRead(path)) {
    XNamespace ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    var strings=new List<string>();if(z.GetEntry("xl/sharedStrings.xml")!=null) strings=Doc(z,"xl/sharedStrings.xml").Descendants(ns+"si").Select(s=>string.Concat(s.Descendants(ns+"t").Select(t=>t.Value))).ToList();
    var wb=Doc(z,"xl/workbook.xml");var properties=wb.Root.Element(ns+"workbookPr");if(properties!=null && new[]{"1","true"}.Contains((string)properties.Attribute("date1904")))throw new Exception("Het Excel-1904-datumsysteem is niet ondersteund. Gebruik CSV.");XNamespace rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    var sheets=wb.Descendants(ns+"sheet").ToList();var relations=Doc(z,"xl/_rels/workbook.xml.rels");
    foreach(var sheet in sheets) {
     var id=(string)sheet.Attribute(rel+"id");var relation=relations.Root.Elements().First(r=>(string)r.Attribute("Id")==id);var target=(string)relation.Attribute("Target");
     var uri=new Uri(new Uri("http://local/xl/workbook.xml"),target);string entry=uri.AbsolutePath.TrimStart('/');var doc=Doc(z,entry);var rows=new List<string[]>();
     foreach(var r in doc.Descendants(ns+"row")) {
      var cells=new SortedDictionary<int,string>();int next=0;
      foreach(var c in r.Elements(ns+"c")) {
       string reference=(string)c.Attribute("r")??"";int col=0;foreach(char ch in reference.TakeWhile(char.IsLetter))col=col*26+(char.ToUpperInvariant(ch)-'A'+1);col=col==0?next:col-1;next=col+1;
       string type=(string)c.Attribute("t");string value=(string)c.Element(ns+"v")??"";
       if(type=="s")value=strings[int.Parse(value,CultureInfo.InvariantCulture)];else if(type=="inlineStr")value=string.Concat(c.Descendants(ns+"t").Select(t=>t.Value));cells[col]=value;
      }
      var values=new string[cells.Count==0?0:cells.Keys.Max()+1];for(int i=0;i<values.Length;i++)values[i]=cells.ContainsKey(i)?cells[i]:"";rows.Add(values);
     }
     if(rows.Any(r=>r.Contains("Af Bij") && r.Contains("Datum")))return rows;
    }throw new Exception("Geen werkblad met ING-kolommen gevonden.");
   }
  }
  public static void Export(string path,IEnumerable<Transaction> transactions) {
   Func<string,string> quote=s=>{s=s??"";if(s.Length>0&&"=+-@".Contains(s.TrimStart().FirstOrDefault()))s="'"+s;return "\""+s.Replace("\"","\"\"")+"\"";};
   using(var w=new StreamWriter(path,false,new UTF8Encoding(true))) {
    w.WriteLine("Datum;Naam / Omschrijving;Rekening;Tegenrekening;Af Bij;Bedrag (EUR);Groep;Mededelingen;Handmatig");
    foreach(var t in transactions)w.WriteLine(string.Join(";",new[]{t.Datum.ToString("dd-MM-yyyy"),t.Naam,t.Rekening,t.Tegenrekening,t.AfBij,Math.Abs(t.Bedrag).ToString("0.00",NL),t.Groep,t.Mededelingen,t.Handmatig?"Ja":"Nee"}.Select(quote)));
   }
  }
 }
}
