using System;
using System.IO;
using System.Linq;
using System.Globalization;
using System.Drawing;
using System.Windows.Forms;
using System.Collections.Generic;
using System.Threading;
using System.Runtime.InteropServices;
using Microsoft.Win32;

#if ENGLISH
[assembly:System.Reflection.AssemblyTitle("SuperCalc (English)")]
[assembly:System.Reflection.AssemblyProduct("SuperCalc – Spreadsheet")]
#else
[assembly:System.Reflection.AssemblyTitle("SuperCalc")]
[assembly:System.Reflection.AssemblyProduct("SuperCalc – Regneark")]
#endif
[assembly:System.Reflection.AssemblyVersion("1.1.0.0")]

static class Ui {
 public static string T(string da, string en){
#if ENGLISH
  return en;
#else
  return da;
#endif
 }
}
static class CalFiles {
 // Register the two applications separately so they can coexist in Open with.
 static readonly string ProgId=Ui.T("SuperCalc.Ark.1","SuperCalc.Ark.EN.1");
 const string Classes=@"Software\Classes\";
 [DllImport("shell32.dll")]
 static extern void SHChangeNotify(int what, uint flags, IntPtr a, IntPtr b);
 [DllImport("shlwapi.dll",CharSet=CharSet.Unicode)]
 static extern int AssocQueryString(uint flags, uint kind, string extension, string verb, System.Text.StringBuilder result, ref uint length);
 public static bool IsDefault(){
  uint len=32768;
  var path=new System.Text.StringBuilder((int)len);
  return AssocQueryString(0,2,".cal","open",path,ref len)==0 &&
   String.Equals(path.ToString(),Application.ExecutablePath,StringComparison.OrdinalIgnoreCase);
 }
 static void Write(string key,string name,string value){
  using(RegistryKey k=Registry.CurrentUser.CreateSubKey(Classes+key))k.SetValue(name,value,RegistryValueKind.String);
 }
 public static void Register(){
  string program="\""+Application.ExecutablePath+"\"";
  Write(ProgId,"",Ui.T("SuperCalc-regneark","SuperCalc worksheet"));
  Write(ProgId+@"\DefaultIcon","",program+",0");
  Write(ProgId+@"\shell\open\command","",program+" \"%1\"");
  Write(ProgId+@"\Application","ApplicationName",Ui.T("SuperCalc","SuperCalc (English)"));
  using(var k=Registry.CurrentUser.CreateSubKey(Classes+@".cal\OpenWithProgids"))
   k.SetValue(ProgId,new byte[0],RegistryValueKind.None);
  // Only supply a default for an unassigned type. Windows keeps any explicit app choice.
  using(var ext=Registry.ClassesRoot.OpenSubKey(".cal")){
   string current=ext==null?null:ext.GetValue("") as string;
   if(String.IsNullOrWhiteSpace(current))Write(".cal","",ProgId);
  }
  SHChangeNotify(0x08000000,0,IntPtr.Zero,IntPtr.Zero);
 }
}
class Ark:Form {
 Book book;
 string path;
 bool dirty;
 DataGridView grid=new DataGridView();
 Label info=new Label(),status=new Label();
 Stack<KeyValuePair<Cell,double>> history=new Stack<KeyValuePair<Cell,double>>();
 Button save,export,undo;
 static Color Ink=Color.FromArgb(21,62,64),Blue=Color.FromArgb(222,239,255),Green=Color.FromArgb(227,247,237);
 [STAThread] static void Main(string[] args){
  Thread.CurrentThread.CurrentCulture=CultureInfo.GetCultureInfo(Ui.T("da-DK","en-GB"));
  Thread.CurrentThread.CurrentUICulture=Thread.CurrentThread.CurrentCulture;
  Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);
  Application.Run(new Ark(args.Length>0?args[0]:null));
 }
 Button ActionButton(FlowLayoutPanel panel,string title,Action action){
  Button z=new Button{Text=title,AutoSize=true,Height=36,BackColor=Color.White,ForeColor=Ink,FlatStyle=FlatStyle.Flat,Padding=new Padding(8,2,8,2),Cursor=Cursors.Hand};
  z.FlatAppearance.BorderSize=0;z.Click+=(a,b)=>action();panel.Controls.Add(z);return z;
 }
 public Ark(string start){
  Text=Ui.T("Regneark  |  SuperCalc 5.5","Worksheet  |  SuperCalc 5.5");Font=new Font("Segoe UI",10);Size=new Size(1230,800);MinimumSize=new Size(800,460);
  StartPosition=FormStartPosition.CenterScreen;BackColor=Color.White;ForeColor=Ink;AutoScaleMode=AutoScaleMode.Dpi;
  var top=new FlowLayoutPanel{Dock=DockStyle.Top,Height=64,BackColor=Ink,Padding=new Padding(12,9,0,0),WrapContents=false};
  top.Controls.Add(new Label{Text="SuperCalc  /  5.5",Font=new Font(Font,FontStyle.Bold),ForeColor=Color.White,AutoSize=true,Margin=new Padding(5,12,22,0)});
  ActionButton(top,Ui.T("Åbn fil…","Open file…"),Choose).BackColor=Color.FromArgb(143,240,197);
  save=ActionButton(top,Ui.T("Gem ark…","Save workbook…"),()=>Save(false));
  export=ActionButton(top,Ui.T("Gem til Excel…","Export to Excel…"),()=>Save(true));
  undo=ActionButton(top,Ui.T("Fortryd","Undo"),Undo);
  Button link=null;
  Action refreshLink=()=>{
   bool active=CalFiles.IsDefault();
   link.Text=active?Ui.T(".CAL tilknyttet",".CAL associated"):Ui.T("Tilknyt .CAL","Associate .CAL");
   link.Enabled=!active;
   link.BackColor=active?Color.FromArgb(202,240,222):Color.White;
  };
  link=ActionButton(top,Ui.T("Tilknyt .CAL","Associate .CAL"),()=>{
   try{
    CalFiles.Register();
    refreshLink();
    info.Text=link.Enabled?Ui.T("Vælg SuperCalc under Åbn med → Vælg en anden app → Altid i Stifinder.","In File Explorer, choose Open with → Choose another app → SuperCalc (English) → Always."):
     Ui.T("Dobbeltklik på en .CAL-fil i Stifinder for at åbne den her.","Double-click a .CAL file in File Explorer to open it here.");
   }catch(Exception e){MessageBox.Show(this,e.Message,Ui.T("Kunne ikke tilknytte .CAL-filer","Could not associate .CAL files"));}
  });
  var tip=new ToolTip();
  tip.SetToolTip(link,Ui.T("Brug dette program, når du dobbeltklikker på en .CAL-fil i Stifinder.","Use this program when you double-click a .CAL file in File Explorer."));
  Shown+=(sender,args)=>refreshLink();
  undo.Enabled=save.Enabled=export.Enabled=false;
  info.Dock=DockStyle.Top;info.Height=42;info.Padding=new Padding(15,0,0,0);info.TextAlign=ContentAlignment.MiddleLeft;info.AutoEllipsis=true;
  info.Text=Ui.T("Åbn en .CAL-fil fra SuperCalc 5.5 A eller et gemt .scark-ark. Du kan også trække filen ind i vinduet.","Open a SuperCalc 5.5 A .CAL file or a saved .scark workbook. You can also drag a file into this window.");
  status.Dock=DockStyle.Bottom;status.Height=48;status.TextAlign=ContentAlignment.MiddleLeft;status.Padding=new Padding(14,0,0,0);
  status.Text=Ui.T("Originalen bevares. Gem en arbejdskopi med »Gem ark« for at fortsætte senere.","The original file stays unchanged. Choose “Save workbook” to keep a working copy.");
  grid.Dock=DockStyle.Fill;grid.BackgroundColor=Color.FromArgb(244,248,247);grid.BorderStyle=BorderStyle.None;grid.GridColor=Color.FromArgb(214,227,225);
  grid.AllowUserToAddRows=grid.AllowUserToDeleteRows=grid.AllowUserToResizeRows=false;grid.VirtualMode=true;
  grid.RowHeadersWidth=65;grid.RowTemplate.Height=27;grid.ColumnHeadersHeight=30;grid.EnableHeadersVisualStyles=false;
  grid.ColumnHeadersDefaultCellStyle.BackColor=Color.FromArgb(225,237,235);
  grid.ColumnHeadersDefaultCellStyle.Alignment=DataGridViewContentAlignment.MiddleCenter;
  grid.DefaultCellStyle.SelectionBackColor=Color.FromArgb(25,107,103);grid.DefaultCellStyle.SelectionForeColor=Color.White;
  grid.DefaultCellStyle.Padding=new Padding(4,0,4,0);
  grid.CellValueNeeded+=(a,e)=>{Cell x=At(e.RowIndex,e.ColumnIndex);if(x!=null)e.Value=ShowValue(x);};
  grid.CellFormatting+=(a,e)=>{
   Cell x=At(e.RowIndex,e.ColumnIndex);if(x==null)return;
   e.CellStyle.BackColor=x.locked||x.value==null?Color.PeachPuff:x.input?Blue:x.calc?Green:Color.White;
   if(x.value is double){
    e.CellStyle.Alignment=DataGridViewContentAlignment.MiddleRight;
    if(x.calc&&!x.date&&Math.Abs((double)x.value)>=0.0001){
     e.Value=((double)x.value).ToString("#,##0.00##");e.FormattingApplied=true;
    }
   }else if(x.value is string){
    string label=((string)x.value).Trim();
    if(label.Length>12&&(label.Trim('*','-').Length==0||label.StartsWith("**")&&label.EndsWith("**"))){
     e.Value=label.Trim('*','-',' ');e.FormattingApplied=true;
     e.CellStyle.BackColor=Ink;e.CellStyle.ForeColor=Color.White;
     e.CellStyle.Alignment=DataGridViewContentAlignment.MiddleCenter;
    }
   }
  };
  grid.RowPostPaint+=(a,e)=>TextRenderer.DrawText(e.Graphics,(e.RowIndex+1).ToString(),Font,new Rectangle(e.RowBounds.Left,e.RowBounds.Top,grid.RowHeadersWidth-5,e.RowBounds.Height),Ink,TextFormatFlags.Right|TextFormatFlags.VerticalCenter);
  grid.CellBeginEdit+=(a,e)=>{Cell x=At(e.RowIndex,e.ColumnIndex);e.Cancel=x==null||!x.input;};
  grid.CellValidating+=(a,e)=>{
   Cell x=At(e.RowIndex,e.ColumnIndex);double n;
   if(grid.IsCurrentCellInEditMode&&x!=null&&x.input&&!Number(e.FormattedValue,out n)){
    e.Cancel=true;info.Text=Ui.T("Skriv et tal, fx 12,5. Tryk Esc for at annullere.","Enter a number such as 12.5 or 12,5. Press Esc to cancel.");
   }
  };
  grid.CellValuePushed+=(a,e)=>{
   Cell x=At(e.RowIndex,e.ColumnIndex);double n;
   if(x!=null&&x.input&&Number(e.Value,out n)&&n!=(double)x.value){
    history.Push(new KeyValuePair<Cell,double>(x,(double)x.value));x.value=n;UpdateBook();
   }
  };
  grid.CurrentCellChanged+=(a,e)=>Detail();
  grid.CellEndEdit+=(a,e)=>Detail();
  Controls.Add(grid);Controls.Add(info);Controls.Add(top);Controls.Add(status);
  AllowDrop=true;DragEnter+=(a,e)=>{if(e.Data.GetDataPresent(DataFormats.FileDrop))e.Effect=DragDropEffects.Copy;};
  DragDrop+=(a,e)=>{string[] files=e.Data.GetData(DataFormats.FileDrop) as string[];if(files!=null&&files.Length>0)LoadPath(files[0]);};
  FormClosing+=(a,e)=>{e.Cancel=!Proceed();};
  if(start!=null)Shown+=(a,e)=>LoadPath(start);
 }
 bool Number(object a,out double n){
  return Double.TryParse(Convert.ToString(a).Trim().Replace(',','.'),NumberStyles.Float,CultureInfo.InvariantCulture,out n)&&!Double.IsNaN(n)&&!Double.IsInfinity(n);
 }
 string ShowValue(Cell x){
  if(x.value==null)return x.locked?Ui.T("Ikke læst","Unreadable"):Ui.T("Regnefejl","Calculation error");
  if(x.date&&x.value is double)return DateTime.FromOADate((double)x.value).ToString(Ui.T("dd-MM-yyyy","dd MMM yyyy"));
  return x.value is double?((double)x.value).ToString(x.input?"G15":"G12"):(string)x.value;
 }
 Cell At(int r,int c){Cell x;return book!=null&&c>=0&&r>=0&&book.cells.TryGetValue((r+1)*256+c,out x)?x:null;}
 void Detail(){
  if(book==null||grid.CurrentCell==null)return;
  Cell x=At(grid.CurrentCell.RowIndex,grid.CurrentCell.ColumnIndex);
  info.Text=x==null?"":x.addr+"     "+(x.formula!=null?"= "+x.formula+"       →       ":x.input?Ui.T("Indtast et tal     ·     ","Enter a number     ·     "):x.locked?Ui.T("Ikke oversat     ·     ","Unsupported     ·     "):"")+ShowValue(x);
 }
 void RefreshStatus(){
  Text=(dirty?"* ":"")+Path.GetFileName(path)+"   |   SuperCalc 5.5";
  undo.Enabled=history.Count>0;
  int bad=book.cells.Values.Count(x=>x.locked||x.value==null);
  status.BackColor=bad>0||book.partial?Color.PeachPuff:Color.White;
  int count=book.cells.Values.Count(x=>x.formula!=null);
  string warnings=book.partial?Ui.T("Ufuldstændig fil. ","Incomplete file. "):"";
  if(bad>0)warnings+=bad+Ui.T(" orange celler kan ikke genberegnes. ",bad==1?" orange cell cannot be recalculated. ":" orange cells cannot be recalculated. ");
  status.Text=warnings+count+Ui.T(" formler",count==1?" formula":" formulas")+"     •     "+
   Ui.T("Blå tal kan ændres. Grønne celler genberegnes automatisk.","Edit blue numbers. Green cells recalculate automatically.");
 }
 void UpdateBook(){dirty=true;book.Calculate();RefreshStatus();grid.Invalidate();Detail();}
 void Undo(){
  if(!grid.EndEdit()||history.Count==0)return;
  var item=history.Pop();item.Key.value=item.Value;UpdateBook();grid.CurrentCell=grid[item.Key.c,item.Key.r-1];
 }
 bool Proceed(){
  if(!grid.EndEdit())return false;
  if(!dirty)return true;
  var answer=MessageBox.Show(this,Ui.T("Vil du gemme dine ændringer som en arbejdskopi?","Save your changes to a working copy?"),Ui.T("Gem ark","Save workbook"),MessageBoxButtons.YesNoCancel);
  return answer==DialogResult.No||(answer==DialogResult.Yes&&Save(false));
 }
 void Choose(){
  using(var dlg=new OpenFileDialog{Filter=Ui.T("Regneark (*.cal, *.bak, *.scark)|*.cal;*.bak;*.scark|Alle filer|*.*","Workbooks (*.cal, *.bak, *.scark)|*.cal;*.bak;*.scark|All files|*.*")})
   if(dlg.ShowDialog(this)==DialogResult.OK)LoadPath(dlg.FileName);
 }
 void LoadPath(string file){
  if(!Proceed())return;
  try{
   Book next=Store.Open(file);
   grid.Columns.Clear();book=next;path=file;history.Clear();dirty=false;
   for(int c=0;c<book.cols;c++){
    grid.Columns.Add(new DataGridViewTextBoxColumn{HeaderText=Book.Column(c),Width=c==0?266:122,SortMode=DataGridViewColumnSortMode.NotSortable});
   }
   grid.RowCount=book.rows;grid.Columns[0].Frozen=true;
   save.Enabled=export.Enabled=true;RefreshStatus();Detail();
   if(book.partial||book.cells.Values.Any(x=>x.locked))MessageBox.Show(this,Ui.T("Arket er kun delvist oversat. Orange celler kan mangle eller vise gamle værdier. Kontrollér resultaterne før brug.","Only part of this worksheet could be converted. Orange cells may be blank or show old values. Check the results before using them."));
  }catch(Exception e){MessageBox.Show(this,e.Message,Ui.T("Filen kunne ikke åbnes","Could not open file"));}
 }
 bool Save(bool excel){
  if(book==null||!grid.EndEdit())return false;
  string ext=excel?"xlsx":"scark";
  using(var d=new SaveFileDialog{Filter=excel?Ui.T("Excel med formler|*.xlsx","Excel workbook with formulas|*.xlsx"):Ui.T("Arbejdskopi|*.scark","Working copy|*.scark"),DefaultExt=ext,FileName=Path.GetFileNameWithoutExtension(path)+"."+ext}){
   if(d.ShowDialog(this)!=DialogResult.OK)return false;
   try{
    if(!d.FileName.EndsWith("."+ext,StringComparison.OrdinalIgnoreCase))throw new Exception(Ui.T("Vælg en fil med endelsen .","Choose a file with the extension .")+ext);
    Store.Save(book,d.FileName,excel);
    if(!excel){dirty=false;path=d.FileName;RefreshStatus();}
    info.Text=Ui.T("Gemt i ","Saved to ")+d.FileName;return true;
   }catch(Exception e){MessageBox.Show(this,e.Message,Ui.T("Kunne ikke gemme","Could not save file"));return false;}
  }
 }
 protected override bool ProcessCmdKey(ref Message msg,Keys key){
  if(key==(Keys.Control|Keys.O)){Choose();return true;}
  if(key==(Keys.Control|Keys.S)&&book!=null){Save(false);return true;}
  if(key==(Keys.Control|Keys.Z)&&!grid.IsCurrentCellInEditMode){Undo();return true;}
  return base.ProcessCmdKey(ref msg,key);
 }
}
