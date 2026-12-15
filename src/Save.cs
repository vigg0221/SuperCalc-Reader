using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Security;
using System.Collections.Generic;
static class Store {
 static InvalidDataException InvalidCopy(){
  return new InvalidDataException(Ui.T("Arbejdskopien er beskadiget eller ufuldstændig.","The working copy is damaged or incomplete."));
 }
 public static Book Open(string path){
  if(new FileInfo(path).Length>20000000)throw new Exception(Ui.T("Filen er for stor.","The file is too large."));
  byte[] raw=File.ReadAllBytes(path);
  if(Encoding.ASCII.GetString(raw,0,Math.Min(6,raw.Length))!="SCARK1")return new Book(raw);
  if(raw.Length<10)throw InvalidCopy();
  using(BinaryReader rd=new BinaryReader(new MemoryStream(raw))){
   rd.ReadBytes(6);int len=rd.ReadInt32();
   if(len<32||len>raw.Length-10||(raw.Length-10-len)%12!=0)throw InvalidCopy();
   Book s=new Book(rd.ReadBytes(len));
   while(rd.BaseStream.Position<raw.Length){
    Cell x;
    if(!s.cells.TryGetValue(rd.ReadInt32(),out x))throw InvalidCopy();
    double n=rd.ReadDouble();
    if(!x.input||Double.IsNaN(n)||Double.IsInfinity(n))throw InvalidCopy();
    x.value=n;
   }
   s.Calculate();return s;
  }
 }
 public static void Save(Book s,string file,bool excel){
  using(var ms=new MemoryStream()){
   if(excel)Export(s,ms);
   else{
    var w=new BinaryWriter(ms);w.Write(Encoding.ASCII.GetBytes("SCARK1"));w.Write(s.b.Length);w.Write(s.b);
    foreach(var item in s.cells)if(item.Value.input&&!object.Equals(item.Value.value,item.Value.original)){
     w.Write(item.Key);w.Write((double)item.Value.value);
    }
    w.Flush();
   }
   File.WriteAllBytes(file,ms.ToArray());
  }
 }
 static string Esc(string text){return SecurityElement.Escape(new string(text.Where(c=>c>=32||c=='\n'||c=='\t').ToArray()));}
 static void Export(Book s,Stream stream){
  using(var zip=new ZipArchive(stream,ZipArchiveMode.Create,true)){
   Action<string,string> put=(path,text)=>{using(var w=new StreamWriter(zip.CreateEntry(path).Open(),new UTF8Encoding(false)))w.Write(text);};
   const string ns="http://schemas.openxmlformats.org/",main=ns+"spreadsheetml/2006/main",rel=ns+"officeDocument/2006/relationships",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.";
   string links="<Relationships xmlns='"+ns+"package/2006/relationships'>";
   put("[Content_Types].xml","<Types xmlns='"+ns+"package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='"+mime+"sheet.main+xml'/><Override PartName='/xl/styles.xml' ContentType='"+mime+"styles+xml'/><Override PartName='/xl/worksheets/sheet1.xml' ContentType='"+mime+"worksheet+xml'/></Types>");
   put("_rels/.rels",links+"<Relationship Id='rId1' Type='"+rel+"/officeDocument' Target='xl/workbook.xml'/></Relationships>");
   put("xl/_rels/workbook.xml.rels",links+"<Relationship Id='rId1' Type='"+rel+"/worksheet' Target='worksheets/sheet1.xml'/><Relationship Id='rId2' Type='"+rel+"/styles' Target='styles.xml'/></Relationships>");
   put("xl/workbook.xml","<workbook xmlns='"+main+"' xmlns:r='"+rel+"'><sheets><sheet name='SuperCalc' sheetId='1' r:id='rId1'/></sheets><calcPr calcMode='auto' fullCalcOnLoad='1'/></workbook>");
   string fills="<fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill>";
   foreach(string color in new[]{"FFE2F1FF","FFE5F6ED","FFFFDFB2"})fills+="<fill><patternFill patternType='solid'><fgColor rgb='"+color+"'/><bgColor indexed='64'/></patternFill></fill>";
   string xf="";
   foreach(int i in new[]{0,2,3,4,3})xf+="<xf fontId='0' borderId='0' fillId='"+i+"' xfId='0' applyFill='1' applyNumberFormat='1' numFmtId='"+(xf.Length>0&&i==3&&xf.Contains("fillId='4'")?14:0)+"'/>";
   put("xl/styles.xml","<styleSheet xmlns='"+main+"'><fonts count='1'><font><sz val='11'/><name val='Calibri'/></font></fonts><fills count='5'>"+fills+"</fills><borders count='1'><border/></borders><cellStyleXfs count='1'><xf numFmtId='0' fontId='0' fillId='0' borderId='0'/></cellStyleXfs><cellXfs count='5'>"+xf+"</cellXfs><cellStyles count='1'><cellStyle name='Normal' xfId='0' builtinId='0'/></cellStyles></styleSheet>");
   StringBuilder xml=new StringBuilder("<worksheet xmlns='"+main+"'><cols><col min='1' max='1' width='34' customWidth='1'/><col min='2' max='256' width='18' customWidth='1'/></cols><sheetData>");
   int row=0;
   foreach(var x in s.cells.Values){
    if(x.r!=row){if(row>0)xml.Append("</row>");xml.Append("<row r='"+x.r+"'>");row=x.r;}
    int st=x.locked?3:x.date?4:x.input?1:x.calc?2:0;
    string tag="<c r='"+x.addr+"' s='"+st+"'";
    if(x.value is string&&x.formula==null)xml.Append(tag+" t='inlineStr'><is><t xml:space='preserve'>"+Esc((string)x.value)+"</t></is></c>");
    else{
     xml.Append(tag+(x.value is string?" t='str'":x.value==null?" t='e'":"")+">");
     if(x.formula!=null)xml.Append("<f>"+Esc(x.formula)+"</f>");
     xml.Append("<v>"+(x.value==null?"#N/A":x.value is double?Book.Num((double)x.value):Esc((string)x.value))+"</v></c>");
    }
   }
   put("xl/worksheets/sheet1.xml",xml.Append("</row></sheetData></worksheet>").ToString());
  }
 }
}
