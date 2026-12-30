using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web.Script.Serialization;
namespace INGGroeper {
 public class Transaction {
  public DateTime Datum {get;set;} public string Naam {get;set;} public string Rekening {get;set;} public string Tegenrekening {get;set;}
  public string Code {get;set;} public string AfBij {get;set;} public decimal Bedrag {get;set;} public string Mutatiesoort {get;set;}
  public string Mededelingen {get;set;} public decimal? Saldo {get;set;} public string Tag {get;set;}
  public string Groep {get;set;} public bool Handmatig {get;set;}
 }
 public class Rule { public int Prioriteit {get;set;} public string Groep {get;set;} public string Veld {get;set;} public string Zoektekst {get;set;} public string Richting {get;set;} }
 public class Settings { public List<string> Groepen {get;set;} = new List<string>(); public List<Rule> Regels {get;set;} = new List<Rule>(); }
 public static class Rules {
  public static readonly string Folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "INGGroeper");
  public static readonly string FileName = Path.Combine(Folder,"groepen.json");
  public static Settings Defaults() { return new Settings { Groepen = new List<string>{"Nog indelen","Sparen","Salaris","Belastingen","Webwinkels","Boodschappen","Brandstof"}, Regels = new List<Rule> {
   new Rule{Prioriteit=10,Groep="Sparen",Veld="Naam",Zoektekst="Oranje Spaarrekening",Richting="Alle"},
   new Rule{Prioriteit=20,Groep="Salaris",Veld="Mededelingen",Zoektekst="Salaris",Richting="Bij"},
   new Rule{Prioriteit=30,Groep="Belastingen",Veld="Naam",Zoektekst="BELASTINGDIENST",Richting="Alle"},
   new Rule{Prioriteit=40,Groep="Webwinkels",Veld="Mededelingen",Zoektekst="aliexpress.com",Richting="Alle"},
   new Rule{Prioriteit=50,Groep="Boodschappen",Veld="Naam",Zoektekst="ALBERT HEIJN",Richting="Alle"}
  }}; }
  public static Settings Load() { if(!File.Exists(FileName)) return Defaults(); var s=new JavaScriptSerializer().Deserialize<Settings>(File.ReadAllText(FileName)); Validate(s); return s; }
  public static void Validate(Settings s) {
   if(s==null || s.Groepen==null || s.Regels==null) throw new Exception("Ongeldige JSON-instellingen.");
   s.Groepen=s.Groepen.Select(x=>(x??"").Trim()).Where(x=>x.Length>0).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
   if(!s.Groepen.Contains("Nog indelen")) s.Groepen.Insert(0,"Nog indelen");
   foreach(var r in s.Regels) if(r==null || !s.Groepen.Contains(r.Groep) || string.IsNullOrWhiteSpace(r.Zoektekst) || !new[]{"Naam","Mededelingen","Naam + Mededelingen","Tegenrekening"}.Contains(r.Veld) || !new[]{"Alle","Af","Bij"}.Contains(r.Richting)) throw new Exception("Controleer groep, veld, zoektekst en richting van iedere regel.");
  }
  public static void Save(Settings s) { Validate(s); Directory.CreateDirectory(Folder); var tmp=FileName+".tmp"; File.WriteAllText(tmp,new JavaScriptSerializer().Serialize(s)); if(File.Exists(FileName)) File.Replace(tmp,FileName,FileName+".bak"); else File.Move(tmp,FileName); }
  public static void Apply(Transaction t,Settings s) {
   if(t.Handmatig && s.Groepen.Contains(t.Groep)) return;
   t.Handmatig=false; t.Groep="Nog indelen";
   foreach(var r in s.Regels.OrderBy(r=>r.Prioriteit)) {
    string value=r.Veld=="Naam"?t.Naam:r.Veld=="Mededelingen"?t.Mededelingen:r.Veld=="Tegenrekening"?t.Tegenrekening:t.Naam+" "+t.Mededelingen;
    if((r.Richting=="Alle" || r.Richting==t.AfBij) && (value??"").IndexOf(r.Zoektekst,StringComparison.OrdinalIgnoreCase)>=0) {t.Groep=r.Groep; break;}
   }
  }
 }
}
