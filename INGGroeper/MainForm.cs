using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
namespace INGGroeper {
 public class MainForm:Form {
  Settings settings; List<Transaction> all=new List<Transaction>();
  DataGridView grid=new DataGridView(),summary=new DataGridView();
  ComboBox targetGroup=new ComboBox();CheckBox onlyUnassigned=new CheckBox();Button assign=new Button();
  ComboBox group=new ComboBox();TextBox search=new TextBox();DateTimePicker from=new DateTimePicker(),to=new DateTimePicker();Label status=new Label();ProgressBar progress=new ProgressBar();FlowLayoutPanel bar=new FlowLayoutPanel();bool refreshing;
  public MainForm() {
   Text="ING Afschriften Groeperen";Width=1450;Height=850;MinimumSize=new Size(1000,650);StartPosition=FormStartPosition.CenterScreen;Font=new Font("Segoe UI",9);
   try{settings=Rules.Load();}catch(Exception ex){MessageBox.Show("Groepenbestand kon niet worden geladen. De app wordt gesloten om overschrijven te voorkomen.\n"+ex.Message);Shown+=(s,e)=>Close();settings=Rules.Defaults();}
   bar.Dock=DockStyle.Top;bar.Height=115;bar.Padding=new Padding(8);bar.WrapContents=true;
   Button("ING-bestand openen",async()=>await Open());Button("Groepen en regels",Manage);Button("Regel uit selectie",FromSelection);Button("Opnieuw indelen",()=>{foreach(var t in all)Rules.Apply(t,settings);RefreshView();});Button("Exporteer selectieperiode",Export);
   bar.SetFlowBreak(bar.Controls[bar.Controls.Count-1],true);
   bar.Controls.Add(new Label{Text="Van",AutoSize=true,Margin=new Padding(3,8,3,3)});from.Width=125;from.Format=DateTimePickerFormat.Short;from.ShowCheckBox=true;from.Checked=false;bar.Controls.Add(from);
   bar.Controls.Add(new Label{Text="t/m",AutoSize=true,Margin=new Padding(3,8,3,3)});to.Width=125;to.Format=DateTimePickerFormat.Short;to.ShowCheckBox=true;to.Checked=false;bar.Controls.Add(to);
   bar.Controls.Add(new Label{Text="Filter groep",AutoSize=true,Margin=new Padding(3,8,3,3)});group.Width=170;group.DropDownStyle=ComboBoxStyle.DropDownList;bar.Controls.Add(group);search.Width=220;bar.Controls.Add(new Label{Text="Zoeken",AutoSize=true,Margin=new Padding(3,8,3,3)});bar.Controls.Add(search);
   onlyUnassigned.Text="Alleen nog in te delen";onlyUnassigned.AutoSize=true;bar.Controls.Add(onlyUnassigned);onlyUnassigned.CheckedChanged+=(s,e)=>RefreshView();
   from.ValueChanged+=(s,e)=>RefreshView();to.ValueChanged+=(s,e)=>RefreshView();group.SelectedIndexChanged+=(s,e)=>RefreshView();search.TextChanged+=(s,e)=>RefreshView();
   var split=new SplitContainer{Dock=DockStyle.Fill,Orientation=Orientation.Horizontal,Size=new Size(1300,650),SplitterDistance=430};
   Setup(grid);Setup(summary);grid.ReadOnly=false;grid.SelectionMode=DataGridViewSelectionMode.FullRowSelect;grid.MultiSelect=false;grid.AutoGenerateColumns=false;
   foreach(var name in new[]{"Datum","Naam","Rekening","Tegenrekening","AfBij","Bedrag","Mutatiesoort","Mededelingen","Saldo","Tag"}) {
    var c=new DataGridViewTextBoxColumn{DataPropertyName=name,HeaderText=name,Name=name,ReadOnly=true,Width=name=="Mededelingen"?440:name=="Naam"?220:130};if(name=="Datum")c.DefaultCellStyle.Format="dd-MM-yyyy";if(name=="Bedrag"||name=="Saldo")c.DefaultCellStyle.Format="N2";grid.Columns.Add(c);
   }
   grid.Columns.Add(new DataGridViewCheckBoxColumn{Name="Selecteren",HeaderText="Selecteer",Width=65});
   grid.Columns["Selecteren"].DisplayIndex=0;
   grid.Columns.Insert(2,new DataGridViewComboBoxColumn{Name="Groep",DataPropertyName="Groep",HeaderText="Groep (bewerkbaar)",Width=180,FlatStyle=FlatStyle.Flat});
   grid.Columns.Add(new DataGridViewCheckBoxColumn{DataPropertyName="Handmatig",HeaderText="Handmatig",ReadOnly=true});
   grid.CurrentCellDirtyStateChanged+=(s,e)=>{if(grid.IsCurrentCellDirty)grid.CommitEdit(DataGridViewDataErrorContexts.Commit);};
   grid.CellValueChanged+=(s,e)=>{if(!refreshing&&e.RowIndex>=0&&e.ColumnIndex==grid.Columns["Groep"].Index){var t=grid.Rows[e.RowIndex].DataBoundItem as Transaction;if(t!=null){t.Handmatig=true;BeginInvoke((Action)RefreshView);}}};
   grid.DataError+=(s,e)=>{e.ThrowException=false;status.Text="Groep ongeldig; controleer de groepenlijst.";};
   var assignmentBar=new FlowLayoutPanel{Dock=DockStyle.Top,Height=75,Padding=new Padding(8),WrapContents=true};
   assignmentBar.Controls.Add(new Label{Text="1. Kies groep",AutoSize=true,Margin=new Padding(3,8,3,3)});
   targetGroup.Width=180;targetGroup.DropDownStyle=ComboBoxStyle.DropDownList;assignmentBar.Controls.Add(targetGroup);
   assignmentBar.Controls.Add(new Label{Text="2. Vink posten aan",AutoSize=true,Margin=new Padding(10,8,3,3)});
   var selectAll=new Button{Text="Alles aanvinken",AutoSize=true};selectAll.Click+=(s,e)=>SetSelection(true);assignmentBar.Controls.Add(selectAll);
   var selectNone=new Button{Text="Selectie wissen",AutoSize=true};selectNone.Click+=(s,e)=>SetSelection(false);assignmentBar.Controls.Add(selectNone);
   assign.Text="3. Indelen in gekozen groep";assign.AutoSize=true;assign.Click+=(s,e)=>AssignSelected();assignmentBar.Controls.Add(assign);
   targetGroup.SelectedIndexChanged+=(s,e)=>UpdateAssignment();
   grid.CellValueChanged+=(s,e)=>{if(!refreshing&&e.ColumnIndex==grid.Columns["Selecteren"].Index)UpdateAssignment();};
   split.Panel1.Controls.Add(grid);split.Panel1.Controls.Add(assignmentBar);split.Panel2.Controls.Add(summary);
   var bottom=new Panel{Dock=DockStyle.Bottom,Height=50};status.Dock=DockStyle.Fill;status.Padding=new Padding(8);progress.Dock=DockStyle.Bottom;progress.Height=7;progress.Style=ProgressBarStyle.Marquee;progress.Visible=false;bottom.Controls.Add(status);bottom.Controls.Add(progress);
   Controls.Add(split);Controls.Add(bottom);Controls.Add(bar);ReloadGroups();RefreshView();
   FormClosing+=(s,e)=>{if(all.Count>0 && MessageBox.Show("Transacties en handmatige indelingen worden niet bewaard bij afsluiten. Heb je zo nodig geëxporteerd?","Afsluiten",MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)e.Cancel=true;};
  }
  static void Setup(DataGridView g){g.Dock=DockStyle.Fill;g.ReadOnly=true;g.AllowUserToAddRows=false;g.AllowUserToDeleteRows=false;g.RowHeadersVisible=false;g.AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.None;g.BackgroundColor=Color.White;}
  void Button(string text,Action action){var b=new Button{Text=text,AutoSize=true,Height=30};b.Click+=(s,e)=>{try{action();}catch(Exception ex){MessageBox.Show(ex.Message,"ING Groeper",MessageBoxButtons.OK,MessageBoxIcon.Error);}};bar.Controls.Add(b);}
  async Task Open(){
   using(var d=new OpenFileDialog{Filter="ING Excel / CSV|*.xlsx;*.csv|Excel|*.xlsx|CSV|*.csv"}){if(d.ShowDialog()!=DialogResult.OK)return;
    if(all.Count>0&&MessageBox.Show("De huidige lijst wordt vervangen. Niet-geëxporteerde handmatige indelingen gaan verloren. Doorgaan?","Bestand openen",MessageBoxButtons.YesNo)!=DialogResult.Yes)return;
    bar.Enabled=false;progress.Visible=true;status.Text="Bestand wordt ingelezen...";
    try{var loaded=await Task.Run(()=>Importer.Load(d.FileName));foreach(var t in loaded)Rules.Apply(t,settings);all=loaded;from.Checked=false;to.Checked=false;RefreshView();}
    catch(Exception ex){MessageBox.Show(ex.Message,"Import mislukt",MessageBoxButtons.OK,MessageBoxIcon.Error);}finally{bar.Enabled=true;progress.Visible=false;}
   }
  }
  void ReloadGroups(){var previous=targetGroup.SelectedItem as string;refreshing=true;targetGroup.Items.Clear();targetGroup.Items.AddRange(settings.Groepen.Cast<object>().ToArray());targetGroup.SelectedIndex=previous!=null&&targetGroup.Items.Contains(previous)?targetGroup.Items.IndexOf(previous):-1;group.Items.Clear();group.Items.Add("Alle groepen");group.Items.AddRange(settings.Groepen.Cast<object>().ToArray());group.SelectedIndex=0;((DataGridViewComboBoxColumn)grid.Columns["Groep"]).DataSource=settings.Groepen.ToList();refreshing=false;UpdateAssignment();}
  List<Transaction> VisibleRows(){return all.Where(t=>(!onlyUnassigned.Checked||t.Groep=="Nog indelen")&&(!from.Checked||t.Datum>=from.Value.Date)&&(!to.Checked||t.Datum<=to.Value.Date)&&(group.SelectedIndex<=0||t.Groep==(string)group.SelectedItem)&&((t.Naam+" "+t.Mededelingen+" "+t.Tegenrekening).IndexOf(search.Text,StringComparison.OrdinalIgnoreCase)>=0)).ToList();}
  void RefreshView(){if(refreshing)return;refreshing=true;var rows=VisibleRows();grid.DataSource=new BindingList<Transaction>(rows);summary.DataSource=rows.GroupBy(t=>t.Groep).Select(g=>new{Groep=g.Key,Aantal=g.Count(),Ontvangsten=g.Where(t=>t.Bedrag>0).Sum(t=>t.Bedrag),Uitgaven=-g.Where(t=>t.Bedrag<0).Sum(t=>t.Bedrag),Saldo=g.Sum(t=>t.Bedrag)}).OrderBy(g=>g.Groep).ToList();foreach(DataGridViewColumn c in summary.Columns){c.Width=c.Index==0?230:150;if(c.Index>1)c.DefaultCellStyle.Format="N2";}status.Text=string.Format("{0} van {1} transacties | Ontvangsten € {2:N2} | Uitgaven € {3:N2} | Saldo € {4:N2} | Nog indelen: {5}",rows.Count,all.Count,rows.Where(t=>t.Bedrag>0).Sum(t=>t.Bedrag),-rows.Where(t=>t.Bedrag<0).Sum(t=>t.Bedrag),rows.Sum(t=>t.Bedrag),rows.Count(t=>t.Groep=="Nog indelen"));foreach(DataGridViewRow row in grid.Rows)row.Cells["Selecteren"].Value=false;grid.ClearSelection();refreshing=false;UpdateAssignment();}
  void SetSelection(bool value){grid.EndEdit();foreach(DataGridViewRow row in grid.Rows)row.Cells["Selecteren"].Value=value;UpdateAssignment();}
  void UpdateAssignment(){assign.Enabled=targetGroup.SelectedItem!=null&&grid.Rows.Cast<DataGridViewRow>().Any(r=>object.Equals(r.Cells["Selecteren"].Value,true));}
  void AssignSelected(){
   grid.EndEdit();var chosen=targetGroup.SelectedItem as string;if(chosen==null)return;
   var selected=grid.Rows.Cast<DataGridViewRow>().Where(r=>object.Equals(r.Cells["Selecteren"].Value,true)).Select(r=>r.DataBoundItem as Transaction).Where(t=>t!=null).ToList();
   if(selected.Count==0)return;
   refreshing=true;try{foreach(var t in selected){t.Groep=chosen;t.Handmatig=true;}}finally{refreshing=false;}
   RefreshView();
  }
  void Manage(){using(var f=new RulesForm(settings,null))if(f.ShowDialog(this)==DialogResult.OK){settings=f.Result;foreach(var t in all)Rules.Apply(t,settings);grid.DataSource=null;ReloadGroups();RefreshView();}}
  void FromSelection(){var t=grid.CurrentRow==null?null:grid.CurrentRow.DataBoundItem as Transaction;if(t==null){MessageBox.Show("Selecteer eerst een transactie.");return;}using(var f=new RulesForm(settings,new Rule{Prioriteit=10,Groep=t.Groep,Veld="Naam",Zoektekst=t.Naam,Richting=t.AfBij}))if(f.ShowDialog(this)==DialogResult.OK){settings=f.Result;foreach(var item in all)Rules.Apply(item,settings);grid.DataSource=null;ReloadGroups();RefreshView();}}
  void Export(){using(var d=new SaveFileDialog{Filter="CSV voor Excel|*.csv",FileName="ING-gegroepeerd.csv"})if(d.ShowDialog()==DialogResult.OK){Importer.Export(d.FileName,VisibleRows());MessageBox.Show("De zichtbare transacties zijn geëxporteerd.");}}
 }
 public class RulesForm:Form {
  TextBox groups=new TextBox();DataGridView grid=new DataGridView();BindingList<Rule> rules;public Settings Result{get;private set;}
  public RulesForm(Settings source,Rule extra){
   Text="Groepen en herkenningsregels";Width=1050;Height=650;StartPosition=FormStartPosition.CenterParent;Font=new Font("Segoe UI",9);
   var serializer=new System.Web.Script.Serialization.JavaScriptSerializer();var copy=serializer.Deserialize<Settings>(serializer.Serialize(source));if(extra!=null)copy.Regels.Add(extra);rules=new BindingList<Rule>(copy.Regels);
   var help=new Label{Dock=DockStyle.Top,Height=75,Padding=new Padding(10),Text="Links: één groep per regel. Rechts: één zoektekst per herkenningsregel.\r\nLaagste prioriteitsgetal wordt eerst geprobeerd; bij gelijke prioriteit geldt de volgorde in de lijst.\r\nZoeken is hoofdletterongevoelig en betekent 'bevat'. Handmatige indelingen blijven behouden."};
   var split=new SplitContainer{Dock=DockStyle.Fill,Size=new Size(1000,450),SplitterDistance=220};groups.Multiline=true;groups.ScrollBars=ScrollBars.Vertical;groups.Dock=DockStyle.Fill;groups.Lines=copy.Groepen.ToArray();split.Panel1.Controls.Add(groups);
   grid.Dock=DockStyle.Fill;grid.AutoGenerateColumns=false;grid.AllowUserToAddRows=true;grid.AllowUserToDeleteRows=true;grid.RowHeadersWidth=30;
   grid.Columns.Add(new DataGridViewTextBoxColumn{DataPropertyName="Prioriteit",HeaderText="Prioriteit",Width=65});
   grid.Columns.Add(new DataGridViewTextBoxColumn{DataPropertyName="Groep",HeaderText="Groep",Width=140});
   grid.Columns.Add(new DataGridViewComboBoxColumn{DataPropertyName="Veld",HeaderText="Zoek in",DataSource=new[]{"Naam","Mededelingen","Naam + Mededelingen","Tegenrekening"},Width=150});
   grid.Columns.Add(new DataGridViewTextBoxColumn{DataPropertyName="Zoektekst",HeaderText="Bevat tekst",Width=200});
   grid.Columns.Add(new DataGridViewComboBoxColumn{DataPropertyName="Richting",HeaderText="Af / Bij",DataSource=new[]{"Alle","Af","Bij"},Width=70});
   grid.DataSource=rules;grid.DataError+=(s,e)=>{e.ThrowException=false;MessageBox.Show("Vul een geldig prioriteitsgetal of een geldige keuzewaarde in.");};split.Panel2.Controls.Add(grid);
   var buttons=new FlowLayoutPanel{Dock=DockStyle.Bottom,Height=75,Padding=new Padding(8)};
   var save=new Button{Text="Opslaan",AutoSize=true};save.Click+=(s,e)=>{try{if(!grid.EndEdit())return;((CurrencyManager)BindingContext[rules]).EndCurrentEdit();var result=new Settings{Groepen=groups.Lines.ToList(),Regels=rules.ToList()};Rules.Save(result);Result=result;DialogResult=DialogResult.OK;}catch(Exception ex){MessageBox.Show(ex.Message,"Niet opgeslagen");}};
   var cancel=new Button{Text="Annuleren",AutoSize=true,DialogResult=DialogResult.Cancel};var remove=new Button{Text="Geselecteerde regel verwijderen",AutoSize=true};remove.Click+=(s,e)=>{if(grid.CurrentRow!=null&&!grid.CurrentRow.IsNewRow)rules.RemoveAt(grid.CurrentRow.Index);};
   buttons.Controls.Add(save);buttons.Controls.Add(cancel);buttons.Controls.Add(remove);buttons.Controls.Add(new Label{Text="JSON: "+Rules.FileName,AutoSize=true});Controls.Add(split);Controls.Add(help);Controls.Add(buttons);CancelButton=cancel;
  }
 }
}
