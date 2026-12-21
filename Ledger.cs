using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using System.Xml.Linq;
using System.Collections.Generic;
using System.Web.Script.Serialization;
using System.Text;
using System.Globalization;
using System.Windows.Forms;
using System.Drawing;
using System.Threading.Tasks;

class Ledger : Form {
 static JavaScriptSerializer json=new JavaScriptSerializer{MaxJsonLength=Int32.MaxValue};
 static string dir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"LedgerStream");
 static string NewFile(){return Path.Combine(dir,Guid.NewGuid()+".jsonl");}
 static string Attr(XElement e,string n){return (string)e.Attribute(n);}
 static IEnumerable<XElement> Nodes(ZipArchive z,string path,string name){
  var entry=z.GetEntry(path);
  if(entry==null)throw new Exception("缺少 "+path);
  using(var s=entry.Open())
  using(var x=XmlReader.Create(s,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null}))
   while(x.Read())if(x.NodeType==XmlNodeType.Element && x.LocalName==name)
    using(var sub=x.ReadSubtree())yield return XElement.Load(sub,LoadOptions.PreserveWhitespace);
 }
 static Dictionary<string,string> Sheets(ZipArchive z){
  var rel=Nodes(z,"xl/_rels/workbook.xml.rels","Relationship").Where(e=>Attr(e,"Type").EndsWith("/worksheet")).ToDictionary(e=>Attr(e,"Id"),e=>new Uri(new Uri("https://local/xl/workbook.xml"),Attr(e,"Target")).AbsolutePath.TrimStart('/'));
  var result=new Dictionary<string,string>();
  foreach(var e in Nodes(z,"xl/workbook.xml","sheet")){
   var key=e.Attributes().First(a=>a.Name.LocalName=="id").Value;
   if(rel.ContainsKey(key))result.Add(Attr(e,"name"),rel[key]);
  }
  return result;
 }
 static string Rich(XElement e){return String.Concat(e.Descendants().Where(t=>t.Name.LocalName=="t" && t.Parent.Name.LocalName!="rPh").Select(t=>t.Value));}
 static string Col(int n){string s="";while(n>0){n--;s=(char)(65+n%26)+s;n/=26;}return s;}
 static IEnumerable<object[]> Excel(string path,string sheet,int start){
  using(var z=ZipFile.OpenRead(path))
  using(var data=new FileStream(NewFile(),FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None,65536,FileOptions.DeleteOnClose))
  using(var index=new FileStream(NewFile(),FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None,65536,FileOptions.DeleteOnClose)){
   var dw=new BinaryWriter(data);var iw=new BinaryWriter(index);
   if(z.GetEntry("xl/sharedStrings.xml")!=null)
    foreach(var e in Nodes(z,"xl/sharedStrings.xml","si")){iw.Write(data.Position);dw.Write(Rich(e));}
   dw.Flush();iw.Flush();
   var dr=new BinaryReader(data);var ir=new BinaryReader(index);
   var dates=new HashSet<int>();
   if(z.GetEntry("xl/styles.xml")!=null){
    var formats=Nodes(z,"xl/styles.xml","numFmt").ToDictionary(e=>int.Parse(Attr(e,"numFmtId")),e=>Attr(e,"formatCode"));
    foreach(var xf in Nodes(z,"xl/styles.xml","cellXfs")){
     int i=0;
     foreach(var e in xf.Elements().Where(t=>t.Name.LocalName=="xf")){
      int id=int.Parse(Attr(e,"numFmtId")??"0");
      if((id>=14&&id<=22)||(id>=27&&id<=36)||(id>=50&&id<=58)||(formats.ContainsKey(id)&&System.Text.RegularExpressions.Regex.IsMatch(System.Text.RegularExpressions.Regex.Replace(formats[id],"\"[^\"]*\"|\\[[^]]*\\]",""),"[yd]",System.Text.RegularExpressions.RegexOptions.IgnoreCase)))dates.Add(i);
      i++;
     }
    }
   }
   bool old=Nodes(z,"xl/workbook.xml","workbookPr").Any(t=>new[]{"1","true"}.Contains(Attr(t,"date1904")));
   int row=0;
   foreach(var r in Nodes(z,Sheets(z)[sheet],"row")){
    row=int.Parse(Attr(r,"r")??(row+1).ToString());
    if(row<start)continue;
    var cells=new List<object>();
    foreach(var c in r.Elements().Where(t=>t.Name.LocalName=="c")){
     string addr=Attr(c,"r")??"",type=Attr(c,"t")??"n";
     int k=0;foreach(char a in addr.TakeWhile(Char.IsLetter))k=checked(k*26+a-64);
     if(k==0)k=cells.Count+1;
     if(k<=cells.Count||k>16384)throw new Exception("欄位位置錯誤 "+addr);
     var v=c.Elements().FirstOrDefault(t=>t.Name.LocalName=="v");
     string raw=v==null?null:v.Value;
     if(String.IsNullOrEmpty(raw)&&c.Elements().Any(t=>t.Name.LocalName=="f")&&type!="str")throw new Exception(addr+" 公式沒有快取值，請先用 Excel 重算並儲存");
     object value=raw;
     if(type=="inlineStr")value=Rich(c);
     else if(raw!=null){
      if(type=="s"){index.Position=8L*int.Parse(raw);data.Position=ir.ReadInt64();value=dr.ReadString();}
      if(type=="b")value=raw=="1";
      if(type=="n"&&raw.Length>0){
       decimal d=decimal.Parse(raw,NumberStyles.Float,CultureInfo.InvariantCulture);
       value=d;
       if(dates.Contains(int.Parse(Attr(c,"s")??"0"))&&d>=1)
        value=DateTime.FromOADate((double)d+(old?1462:d<60?1:0)).ToString(d%1==0?"yyyy-MM-dd":"yyyy-MM-dd HH:mm:ss");
      }
     }
     if(value==null)continue;
     while(cells.Count<k-1)cells.Add(null);
     cells.Add(value);
    }
    if(row==start&&cells.Count==0)throw new Exception("標題列空白");
    if(cells.Count>0){if(start>0&&row>start)throw new Exception("找不到標題列");start=0;yield return cells.ToArray();}
   }
  }
 }
 static string[] Names(object[] row){
  var used=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
  return row.Select((v,i)=>{
   string b=Convert.ToString(v).Trim();if(b=="")b="欄"+Col(i+1);
   string s=b;int n=1;while(!used.Add(s))s=b+"_"+(++n);return s;
  }).ToArray();
 }
 static IEnumerable<object[]> Read(string path){
  using(var f=File.OpenText(path)){
   if(f.ReadLine()!="{\"ledger\":1}")throw new Exception("非本程式的 JSONL 備份");
   string line;long count=0;int width=0;
   while((line=f.ReadLine())!=null){
    if(line.StartsWith("{")){
     if(count==0||line!="{\"rows\":"+(count-1)+"}"||f.ReadLine()!=null)throw new Exception("備份筆數錯誤");
     yield break;
    }
    var row=json.Deserialize<object[]>(line);
    if(count++==0){
     width=row.Length;
     if(width<1||width>16384||!Names(row).Cast<object>().SequenceEqual(row))throw new Exception("標題錯誤");
    }
    if(row.Length!=width||row.Any(v=>v!=null&&!(v is string||v is bool||v is int||v is long||v is decimal||v is double)))throw new Exception("備份欄位錯誤");
    yield return row;
   }
   throw new Exception("備份不完整");
  }
 }
 static long Save(string path,IEnumerable<object[]> rows,Action<long> progress){
  long count=-1;int width=0;
  using(var f=new StreamWriter(path,false,new UTF8Encoding(false),65536)){
   f.WriteLine("{\"ledger\":1}");
   foreach(var source in rows){
    object[] row=source;
    if(++count==0){row=Names(row);width=row.Length;if(width>16384)throw new Exception("超過 Excel 欄數");}
    if(row.Length>width)throw new Exception("第 "+count+" 筆超出標題欄數，請確認標題列");
    if(row.Length<width)Array.Resize(ref row,width);
    f.WriteLine(json.Serialize(row));
    if(count%5000==0)progress(count);
   }
   if(count<0)throw new Exception("沒有標題");
   f.WriteLine("{\"rows\":"+count+"}");
  }
  return count;
 }
 const string ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main", rels="http://schemas.openxmlformats.org/package/2006/relationships", doc="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
 static void Part(ZipArchive z,string path,string body){
  using(var f=new StreamWriter(z.CreateEntry(path).Open()))f.Write(body);
 }
 static void WriteRow(XmlWriter x,object[] row,int n){
  x.WriteStartElement("row",ns);x.WriteAttributeString("r",n.ToString());
  for(int i=0;i<row.Length;i++){
   object v=row[i];if(v==null)continue;
   x.WriteStartElement("c",ns);x.WriteAttributeString("r",Col(i+1)+n);
   if(v is string){
    string s=(string)v;if(s.Length>32767)throw new Exception("文字過長 "+Col(i+1)+n);
    x.WriteAttributeString("t","inlineStr");x.WriteStartElement("is",ns);x.WriteStartElement("t",ns);
    x.WriteAttributeString("xml","space",null,"preserve");
    x.WriteString(s);x.WriteEndElement();x.WriteEndElement();
   }else{
    if(v is bool)x.WriteAttributeString("t","b");
    x.WriteElementString("v",ns,v is bool?((bool)v?"1":"0"):Convert.ToString(v,CultureInfo.InvariantCulture));
   }
   x.WriteEndElement();
  }
  x.WriteEndElement();
 }
 static void Export(string path,IEnumerable<object[]> rows,Action<long> progress){
  using(var z=ZipFile.Open(path,ZipArchiveMode.Create))
  using(var it=rows.GetEnumerator()){
   if(!it.MoveNext())throw new Exception("沒有資料");
   var head=it.Current;
   string types="<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/>";
   string book="<workbook xmlns='"+ns+"' xmlns:r='"+doc+"'><sheets>", links="<Relationships xmlns='"+rels+"'>";
   Part(z,"_rels/.rels",links+"<Relationship Id='r1' Type='"+doc+"/officeDocument' Target='xl/workbook.xml'/></Relationships>");
   int j=0;long total=0;bool more=it.MoveNext();
   do{
    string part="worksheets/sheet"+(++j)+".xml";
    types+="<Override PartName='/xl/"+part+"' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>";
    links+="<Relationship Id='r"+j+"' Type='"+doc+"/worksheet' Target='"+part+"'/>";
    book+="<sheet name='資料"+j+"' sheetId='"+j+"' r:id='r"+j+"'/>";
    using(var stream=z.CreateEntry("xl/"+part,CompressionLevel.Fastest).Open())
    using(var x=XmlWriter.Create(stream,new XmlWriterSettings{NewLineHandling=NewLineHandling.Entitize})){
     x.WriteStartElement("worksheet",ns);
     x.WriteStartElement("sheetData",ns);int n=1;WriteRow(x,head,n);
     while(more&&n<1048576){WriteRow(x,it.Current,++n);if(++total%5000==0)progress(total);more=it.MoveNext();}
     x.WriteEndElement();x.WriteStartElement("autoFilter",ns);x.WriteAttributeString("ref","A1:"+Col(head.Length)+n);x.WriteEndElement();x.WriteEndElement();
    }
   }while(more);
   Part(z,"xl/workbook.xml",book+"</sheets></workbook>");
   Part(z,"xl/_rels/workbook.xml.rels",links+"</Relationships>");
   Part(z,"[Content_Types].xml",types+"</Types>");
  }
 }
 class Rule{
  public int field,op,a,b,math;
  public string term,name,label;
  public bool Match(object[] r){
   string s=Convert.ToString(r[field]);
   switch(op){
    case 0:return true;
    case 1:return s.IndexOf(term,StringComparison.OrdinalIgnoreCase)>=0;
    case 2:return s.StartsWith(term,StringComparison.OrdinalIgnoreCase);
    case 3:return s==term;
    case 4:return String.IsNullOrWhiteSpace(s);
    default:decimal x,y;return decimal.TryParse(s,out x)&&decimal.TryParse(term,out y)&&(op==5?x>=y:x<=y);
   }
  }
  public IEnumerable<object[]> Apply(IEnumerable<object[]> rows){
   int k=-1;long n=-1;
   foreach(var source in rows){
    var r=source;
    if(++n==0){
     k=Array.IndexOf(r,name);
     if(k<0)k=r.Length;
     if(math>0&&k<r.Length)throw new Exception("運算請指定新欄名");
    }
    bool hit=n>0&&Match(r);
    if(k==r.Length)Array.Resize(ref r,k+1);
    if(n==0)r[k]=name;
    if(hit){
     if(math==0)r[k]=label;
     else{
      decimal x,y;
      if(!decimal.TryParse(Convert.ToString(r[a]),out x)||!decimal.TryParse(Convert.ToString(r[b]),out y)||(math==4&&y==0))
       throw new Exception("第 "+n+" 筆有空白、非數字或除以零，未套用");
      r[k]=math==1?x+y:math==2?x-y:math==3?x*y:x/y;
     }
    }
    yield return r;
   }
  }
 }
 static ComboBox Box(params string[] items){
  var c=new ComboBox{Width=145,DropDownStyle=ComboBoxStyle.DropDownList};
  if(items.Length>0){c.Items.AddRange(items);c.SelectedIndex=0;}return c;
 }
 ComboBox sheet=Box(),field=Box(),op=Box("全部資料","包含","開始於","等於","空白","大於等於","小於等於"),a=Box(),b=Box(),math=Box("填入文字","加","減","乘","除");
 TextBox term=new TextBox(),name=new TextBox{Text="分類"},label=new TextBox{Width=180};
 NumericUpDown header=new NumericUpDown{Minimum=1,Maximum=1048576,Width=70};
 Label status=new Label{Dock=DockStyle.Bottom,Height=38,Text="請選擇 XLSX 或還原備份"};
 DataGridView grid=new DataGridView{Dock=DockStyle.Fill,ReadOnly=true,AllowUserToAddRows=false,BackgroundColor=Color.White,RowHeadersWidth=80};
 FlowLayoutPanel panel=new FlowLayoutPanel{Dock=DockStyle.Top,AutoSize=true,FlowDirection=FlowDirection.TopDown,WrapContents=false};
 FlowLayoutPanel line;
 string input,current,undo,view;
 List<long> pages=new List<long>();long hits,total;int page;bool busy;
 Rule active=new Rule();
 void Line(params object[] controls){
  line=new FlowLayoutPanel{AutoSize=true,WrapContents=false};
  panel.Controls.Add(line);
  foreach(var c in controls)line.Controls.Add(c as Control??new Label{Text=c.ToString(),AutoSize=true,Padding=new Padding(0,6,0,0)});
 }
 void Button(string title,Action action){
  var btn=new Button{Text=title,AutoSize=true,BackColor=Color.FromArgb(20,93,105),ForeColor=Color.White,FlatStyle=FlatStyle.Flat};
  btn.Click+=(s,e)=>{try{action();}catch(Exception ex){Error(ex);}};
  line.Controls.Add(btn);
 }
 void Error(Exception ex){status.Text="操作失敗";MessageBox.Show(ex.Message,"請確認資料");}
 void Progress(long n){BeginInvoke(new Action(()=>status.Text="處理中  "+n.ToString("N0")+" 筆"));}
 async void Run(Action work,Action done){
  busy=true;panel.Enabled=false;status.Text="處理中…";
  try{await Task.Run(work);done();}catch(Exception e){Error(e);}finally{busy=false;panel.Enabled=true;}
 }
 void ShowPage(){
  grid.Rows.Clear();
  if(pages.Count>0)using(var f=File.OpenRead(view)){
   f.Position=pages[page];
   using(var reader=new StreamReader(f)){
    for(int i=0;i<100;i++){
     string s=reader.ReadLine();if(s==null)break;
     grid.Rows[grid.Rows.Add(json.Deserialize<object[]>(s))].HeaderCell.Value=(page*100+i+1).ToString();
    }
   }
  }
  status.Text=String.Format("符合 {0:N0} / 全部 {1:N0} 筆     第 {2} / {3} 頁     {4}",hits,total,pages.Count==0?0:page+1,pages.Count,active.op==0?"全部資料":"篩選中 · "+grid.Columns[active.field].HeaderText+" "+op.Items[active.op]+" "+active.term);
 }
 void Require(){if(current==null)throw new Exception("請先匯入資料");}
 void LoadView(string path,Rule filter,IEnumerable<object[]> source,bool back){
  string temp=NewFile();var offsets=new List<long>();long h=0,t=0;object[] cols=null;
  Run(()=>{
   try{
   if(source!=null)Save(path,source,Progress);
   using(var f=new StreamWriter(temp,false,new UTF8Encoding(false),65536)){
    foreach(var r in Read(path)){
     if(cols==null){cols=r;continue;}
     if(++t%5000==0)Progress(t);
     if(!filter.Match(r))continue;
     if(h++%100==0){f.Flush();offsets.Add(f.BaseStream.Position);}
     f.WriteLine(json.Serialize(r));
    }
   }
   }catch{File.Delete(temp);if(source!=null)File.Delete(path);throw;}
  },()=>{
   if(path!=current){
    if(!back&&undo!=null)File.Delete(undo);
    undo=current;current=path;
    grid.Columns.Clear();
    foreach(string c in cols){int i=grid.Columns.Add("c"+grid.Columns.Count,c);grid.Columns[i].SortMode=DataGridViewColumnSortMode.NotSortable;}
    foreach(var c in new[]{field,a,b}){int old=c.SelectedIndex;c.Items.Clear();c.Items.AddRange(cols);c.SelectedIndex=Math.Max(0,Math.Min(old,cols.Length-1));}
    op.SelectedIndex=0;term.Clear();
   }
   if(view!=null)File.Delete(view);
   view=temp;active=filter;pages=offsets;hits=h;total=t;page=0;ShowPage();
  });
 }
 void Output(bool backup,bool selected){
  Require();
  var dlg=new SaveFileDialog{Filter=backup?"完整備份|*.jsonl":"Excel|*.xlsx",FileName=backup?"完整備份":selected?"篩選結果":"整理結果"};
  if(dlg.ShowDialog()!=DialogResult.OK)return;
  string dest=dlg.FileName,tmp=dest+"."+Guid.NewGuid()+".tmp";
  if(String.Equals(dest,input,StringComparison.OrdinalIgnoreCase))throw new Exception("請另存新檔");
  Run(()=>{
   try{
    if(backup)File.Copy(current,tmp);
    else Export(tmp,Read(current).Where((r,i)=>!selected||i==0||active.Match(r)),Progress);
    if(File.Exists(dest))File.Replace(tmp,dest,null);else File.Move(tmp,dest);
   }finally{File.Delete(tmp);}
  },()=>status.Text="已儲存 "+dest);
 }
 Ledger(){
  Text="Ledger Stream   /   大量資料工作台";Font=new Font("Microsoft JhengHei UI",10);Width=1200;Height=780;AutoScroll=true;
  Controls.Add(grid);Controls.Add(panel);Controls.Add(status);
  grid.AlternatingRowsDefaultCellStyle.BackColor=Color.FromArgb(239,247,247);
  Line("01   工作表",sheet,"標題列",header);
  Button("選擇 XLSX",()=>{
   var d=new OpenFileDialog{Filter="Excel|*.xlsx"};if(d.ShowDialog()!=DialogResult.OK)return;
   using(var z=ZipFile.OpenRead(d.FileName)){
    var names=Sheets(z).Keys.ToArray();if(names.Length==0)throw new Exception("找不到工作表");
    input=d.FileName;sheet.Items.Clear();sheet.Items.AddRange(names);sheet.SelectedIndex=0;status.Text=input+"   請確認工作表並按匯入";
   }
  });
  Button("匯入",()=>{if(sheet.SelectedIndex<0)throw new Exception("請選擇 XLSX");LoadView(NewFile(),new Rule(),Excel(input,sheet.Text,(int)header.Value),false);});
  Button("還原 JSONL",()=>{
   var d=new OpenFileDialog{Filter="完整備份|*.jsonl"};if(d.ShowDialog()==DialogResult.OK)LoadView(NewFile(),new Rule(),Read(d.FileName),false);
  });
  Line("02   篩選",field,op,term);
  Button("套用篩選",()=>{
   Require();decimal val;
   if(op.SelectedIndex>=5&&!decimal.TryParse(term.Text,out val))throw new Exception("請輸入數字");
   LoadView(current,new Rule{field=field.SelectedIndex,op=op.SelectedIndex,term=term.Text},null,false);
  });
  Button("清除",()=>{Require();op.SelectedIndex=0;term.Clear();LoadView(current,new Rule(),null,false);});
  Line("03   寫入欄名",name,math,label,a,b);
  Action toggle=()=>{label.Visible=math.SelectedIndex==0;a.Visible=b.Visible=!label.Visible;};math.SelectedIndexChanged+=(s,e)=>toggle();toggle();
  Button("套用至符合列",()=>{
   Require();if(name.Text.Trim()==""||hits==0)throw new Exception("請輸入欄名並確認符合筆數");
   var r=new Rule{field=active.field,op=active.op,term=active.term,name=name.Text.Trim(),label=label.Text,math=math.SelectedIndex,a=a.SelectedIndex,b=b.SelectedIndex};
   bool exists=field.Items.Contains(r.name);
   if(!exists&&field.Items.Cast<string>().Any(c=>String.Equals(c,r.name,StringComparison.OrdinalIgnoreCase)))throw new Exception("已有同名欄位，請確認大小寫");
   if(MessageBox.Show((exists?"覆寫":"新增")+r.name+"，依目前顯示結果處理 "+hits+" 筆，完成後清除篩選。","確認批次修改",MessageBoxButtons.OKCancel)!=DialogResult.OK)return;
   LoadView(NewFile(),new Rule(),r.Apply(Read(current)),false);
  });
  Button("復原／重做",()=>{if(undo!=null)LoadView(undo,new Rule(),null,true);});
  Line("04   預覽");
  Button("上一頁",()=>{if(page>0){page--;ShowPage();}});
  Button("下一頁",()=>{if(page+1<pages.Count){page++;ShowPage();}});
  Button("完整備份",()=>Output(true,false));Button("匯出全部 XLSX",()=>Output(false,false));Button("匯出符合列",()=>Output(false,true));
  FormClosing+=(s,e)=>{e.Cancel=busy||current!=null&&MessageBox.Show("關閉後清除暫存。是否已完成備份並離開？","結束",MessageBoxButtons.YesNo)!=DialogResult.Yes;};
 }
 static IEnumerable<object[]> Sample(int n){
  yield return new object[]{"編號","摘要","借方","貸方","摘要"};
  for(int i=0;i<n;i++)yield return new object[]{i.ToString("D8"),i%2==0?"租金 & <央北>":"=測試",100.25m,30,true};
 }
 static void Test(int n){
  string x=NewFile(),y=NewFile(),p=NewFile(),q=NewFile();
  Action<long> log=i=>{};
  string sample=NewFile();
  Export(sample,Sample(1),log);
  using(var z=ZipFile.Open(sample,ZipArchiveMode.Update)){
   z.GetEntry("xl/worksheets/sheet1.xml").Delete();
   Part(z,"xl/sharedStrings.xml","<sst><si><t>標題</t></si><si><r><t>租</t></r><r><t>金</t></r></si></sst>");
   Part(z,"xl/styles.xml","<styleSheet><cellXfs><xf numFmtId='0'/><xf numFmtId='14'/></cellXfs></styleSheet>");
   Part(z,"xl/worksheets/sheet1.xml","<worksheet><sheetData><row r='2'><c r='A2' t='s'><v>0</v></c><c r='C2' t='s'><v>0</v></c></row><row r='3'><c r='A3' t='s'><v>1</v></c><c r='C3' s='1'><v>45292</v></c></row></sheetData></worksheet>");
  }
  var last=Excel(sample,"資料1",2).Last();
  if((string)last[0]!="租金"||last[1]!=null||(string)last[2]!="2024-01-01")throw new Exception("shared/date");
  Export(x,Sample(n),log);
  Save(p,Excel(x,"資料1",1),log);
  var r=new Rule{field=1,term="租金",op=1,name="差額",a=2,b=3,math=2};
  Save(q,r.Apply(Read(p)),log);
  Export(y,Read(q),log);
  int j=-1;
  foreach(var row in Excel(y,"資料1",1)){
   if(++j==0){if((string)row[4]!="摘要_2")throw new Exception();continue;}
   if((string)row[0]!=(j-1).ToString("D8")||!(bool)row[4]||(j%2==1?(decimal)row[5]!=70.25m:row.Length!=5))throw new Exception();
  }
  if(j!=n)throw new Exception();
  if(n>=201){
   Application.EnableVisualStyles();
   using(var ui=new Ledger()){
    var handle=ui.Handle;ui.LoadView(p,r,null,false);
    while(ui.busy){Application.DoEvents();System.Threading.Thread.Sleep(10);}
    if(ui.hits!=(n+1)/2||ui.grid.Rows.Count!=100)throw new Exception("preview");
    ui.page=1;ui.ShowPage();
    if((string)ui.grid.Rows[0].Cells[0].Value!="00000200")throw new Exception("page");
    ui.Hide();
   }
  }
  File.AppendAllText(q,"broken");
  try{Read(q).Count();throw new Exception("invalid backup accepted");}catch(Exception e){if(e.Message!="備份筆數錯誤")throw;}
  Console.WriteLine("PASS "+j+" peak MB "+System.Diagnostics.Process.GetCurrentProcess().PeakWorkingSet64/1048576);
 }
 [STAThread] static void Main(string[] args){
  dir=Path.Combine(dir,Guid.NewGuid().ToString());Directory.CreateDirectory(dir);
  try{
   if(args.Length>0){Test(int.Parse(args[0]));return;}
   Application.EnableVisualStyles();Application.Run(new Ledger());
  }finally{Directory.Delete(dir,true);}
 }
}
