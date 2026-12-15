using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Globalization;
using System.Drawing;
using System.Windows.Forms;
using System.Security;
using System.Threading;

class Cell {
 public int r,c,pos,end,state;
 public object original,value;
 public string formula;
 public bool calc,locked,date;
 public string addr {get{return Book.Column(c)+r;}}
 public bool input {get{return !calc && original is double;}}
}
class Term {
 public string text;
 public object val;
 public double num {get{if(!(val is double))throw new Exception();return (double)val;}}
 public Term(string t, object v){text=t;val=v;}
}
class Book {
 public byte[] b;
 public SortedDictionary<int,Cell> cells=new SortedDictionary<int,Cell>();
 Dictionary<int,int> shared=new Dictionary<int,int>();
 public int rows,cols;
 public bool partial;
 public static string Column(int c){return (c>=26?Column(c/26-1):"")+(char)(65+c%26);}
 public static string Num(double n){return n.ToString("R",CultureInfo.InvariantCulture);}
 int U(int i){return BitConverter.ToUInt16(b,i);}
 string Str(int p,int n){return Encoding.GetEncoding(865).GetString(b,p,n);}
 public Book(byte[] raw){
  b=raw;
  if(b.Length<32||Str(0,12)!="SuperCalc90c")throw new Exception(Ui.T("Ukendt filtype. Programmet er afprøvet med SuperCalc 5.5 A.","Unknown file type. This program has been tested with SuperCalc 5.5 A."));
  int i=12,r=0,c=0;
  while(i+6<b.Length&&!(b[i]==17&&b[i+1]==2&&(b[i+4]==48||b[i+4]==50)))i++;
  while(i+2<=b.Length){
   int k=b[i],p=i+2,e=p+b[i+1];
   if(e>b.Length)break;
   if(k==17&&e-p==2){
    if(U(p)+1<=r)break;
    r=U(p)+1;c=0;
   }else if(k==48||k==50){
    if(k==48){if(p>=e||b[p]<c)break;c=b[p++];}
    if(r==0||c>255||e-p<4)break;
    Cell x=new Cell{r=r,c=c,end=e};
    int t=b[p]&192;
    if(t==0&&e-p>=6&&b[p+4]==34&&b[e-1]==0)x.original=Str(p+5,e-p-6);
    if((t==64||t==128)&&e-p>=14){
     x.pos=p+14;x.calc=t==128;
     if(x.calc&&b[p+13]==1&&b[p+4]==1){
      int n=U(p+11);
      if(x.pos+n<e&&b[x.pos+n]==0){
       x.original=Str(p+5,5).Split('\0')[0]+Str(x.pos,n);x.pos+=n+1;
      }
     }else if(b[p+13]==0||b[p+13]==2){
      double v=BitConverter.ToDouble(b,p+4);
      if(!Double.IsNaN(v)&&!Double.IsInfinity(v))x.original=v;
      if(!x.calc&&x.pos<e-1){
       string s=Str(x.pos,e-x.pos-1).Replace('`','.');
       double plain;
       if(!Double.TryParse(s,NumberStyles.Float,CultureInfo.InvariantCulture,out plain))x.calc=true;
       else x.pos=0;
      }
     }
    }
    x.value=x.original;x.locked=x.original==null;
    cells.Add(r*256+c,x);rows=r;cols=Math.Max(cols,++c);
    if(rows*cols>1500000||cells.Count>150000)throw new Exception(Ui.T("Arket er for stort til denne udgave.","This worksheet is too large for this version."));
   }else break;
   i=e;
  }
  if(cells.Count==0)throw new Exception(Ui.T("Ingen læsbare celler.","No readable cells were found."));
  partial=i>=b.Length||!new byte[]{24,18,37,27,26}.Contains(b[i])||b[b.Length-2]!=26;
  while(i+8<b.Length&&b[i]==24&&b[i+1]>=7&&i+2+b[i+1]<=b.Length){
   shared[U(i+2)]=i;i+=2+b[i+1];
  }
  foreach(Cell x in cells.Values.Where(z=>z.calc&&!z.locked)){
   try{
    Term t=new Parser(this,x,true,0).Read();
    if(!x.date&&!Same(x.original,t.val))throw new Exception();
    x.formula=t.text;
   }catch{x.locked=true;}
  }
  Calculate();
 }
 static bool Same(object a,object b){
  if(a is double&&b is double)return Math.Abs((double)a-(double)b)<1e-9*Math.Max(1,Math.Abs((double)a));
  return object.Equals(a,b);
 }
 public void Calculate(){
  foreach(Cell x in cells.Values)x.state=0;
  foreach(Cell x in cells.Values)if(x.formula!=null)Eval(x,0);
 }
 object Eval(Cell x,int depth){
  if(x.formula==null||x.state==2)return x.value;
  if(x.state==1||depth>100)throw new Exception();
  x.state=1;
  try{
   object v=new Parser(this,x,false,depth).Read().val;
   if(v is double&&(Double.IsInfinity((double)v)||Double.IsNaN((double)v)))throw new Exception();
   x.value=v;
  }catch{x.value=null;}
  x.state=2;return x.value;
 }
 class Parser {
  Book book;Cell cell;byte[] b;int p,end,dr,dc,depth;bool check;
  // Match stored CAL text using the original locale. Use the UI locale when recalculating.
  CultureInfo TextCulture {get{return check?CultureInfo.GetCultureInfo("da-DK"):CultureInfo.CurrentCulture;}}
  public Parser(Book bk,Cell x,bool test,int d){book=bk;cell=x;b=bk.b;p=x.pos;end=x.end;check=test;depth=d;}
  int Peek(){if(p>=end)throw new Exception();return b[p];}
  int Get(){int n=Peek();p++;return n;}
  void Need(int n){if(Get()!=n)throw new Exception();}
  int Word(){int l=Get();return l+256*Get();}
  public Term Read(){
   if(end-p==6&&b[p]==23&&b[p+1]==158){
    p+=2;int key=Word();Need(0);Need(0);
    int i=book.shared[key];p=i+4;end=i+2+b[i+1];
    dr=cell.r-Word()-1;dc=cell.c-Word();
   }
   Term t=Expr(0);Need(0);if(p!=end)throw new Exception();return t;
  }
  Term Ref(int c,int r){
   c+=dc;r+=dr;
   if(r<1||c<0||c>255||r>65536)throw new Exception();
   Cell x;
   object value=0.0;
   if(book.cells.TryGetValue(r*256+c,out x)){
    if(x==cell)throw new Exception();
    value=check?x.original:book.Eval(x,depth+1);
    if(value==null)throw new Exception();
   }
   return new Term(Column(c)+r,value);
  }
  Term Atom(){
   int k=Get();
   if(k==128){Need(0);return Ref(Get(),Word());}
   if(k==13){Term t=Expr(0);Need(14);return new Term("("+t.text+")",t.val);}
   if(k==2){Term t=Atom();return new Term("(-"+t.text+")",-t.num);}
   if(k==34){
    int s=p;while(Get()!=34){}
    string v=book.Str(s,p-s-1);return new Term("\""+v+"\"",v);
   }
   if(k>=24&&k<=31){
    int n=k==24?8:k==27?4:k-24;byte[] buf=new byte[8];
    for(int j=8-n;j<8;j++)buf[j]=(byte)Get();
    double v=BitConverter.ToDouble(buf,0);
    if(Double.IsInfinity(v)||Double.IsNaN(v))throw new Exception();
    return new Term(Num(v),v);
   }
   if(k==96||k>=48&&k<=57){
    int s=p-1;while(Peek()==96||Peek()>=48&&Peek()<=57)p++;
    double n=Double.Parse(book.Str(s,p-s).Replace('`','.'),CultureInfo.InvariantCulture);
    return new Term(Num(n),n);
   }
   if(k==23){
    int fn=Get();
    if(fn==39){cell.date=true;return new Term("TODAY()",DateTime.Today.ToOADate());}
    Need(13);
    if(fn==160){
     Need(192);Need(0);int c=Get(),r=Word(),c2=Get(),r2=Word();Need(14);
     if(c2<c||r2<r||(c2-c+1)*(r2-r+1)>150000)throw new Exception();
     double sum=0;
     for(int y=r;y<=r2;y++)for(int x=c;x<=c2;x++){object v=Ref(x,y).val;if(v is double)sum+=(double)v;}
     return new Term("SUM("+Ref(c,r).text+":"+Ref(c2,r2).text+")",sum);
    }
    Term a=Expr(0);
    if(fn==198){Need(14);return new Term(a.text,a.num.ToString("G15",TextCulture));}
    int digits=0;
    if(Peek()==22){Get();digits=checked((int)Expr(0).num);}
    Need(14);
    if(Math.Abs(digits)>12)throw new Exception();
    double scale=Math.Pow(10,digits),z=a.num*scale;
    string name=fn==143?"ROUNDUP":fn==144?"ROUND":fn==145?"TRUNC":null;
    if(name==null)throw new Exception();
    double m=fn==143?Math.Sign(z)*Math.Ceiling(Math.Abs(z)):fn==144?Math.Round(z,MidpointRounding.AwayFromZero):Math.Truncate(z);
    return new Term(name+"("+a.text+","+digits+")",m/scale);
   }
   throw new Exception();
  }
  Term Expr(int min){
   Term a=Atom();
   while(true){
    int op=Peek(),prec=op==21?1:op==1||op==2?2:op==3||op==4?3:0;
    if(prec<=min)return a;
    Get();Term q=Expr(prec);
    if(op==21)a=new Term(a.text+"&"+q.text,Convert.ToString(a.val,TextCulture)+Convert.ToString(q.val,TextCulture));
    else a=new Term(a.text+" +-*/"[op]+q.text,op==1?a.num+q.num:op==2?a.num-q.num:op==3?a.num*q.num:a.num/q.num);
   }
  }
 }
}

