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

partial class Ledger : Form {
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
 class Edit {
  public int row,col;
  public object value;
  public long Key {get{return ((long)row<<32)+(uint)col;}}
 }
 class Session {
  public string file;
  public Edit[] changes;
  public Rule[] filters;
  public int position;
  public string original;
 }
 static string home;
 static string Marker {get{return Path.Combine(home,"last.json");}}
 static long Key(int row,int col){return ((long)row<<32)+(uint)col;}
 Dictionary<long,Edit> edits=new Dictionary<long,Edit>(),previous;
 List<int> ids=new List<int>();
 string saved,original;
 bool dirtyFilter;
 Label stats=new Label{Dock=DockStyle.Bottom,Height=26,Padding=new Padding(8,3,0,0),BackColor=Color.FromArgb(222,237,240)};
 Timer timer=new Timer{Interval=110};
 static void Atomic(string path,string text){
  string tmp=path+".tmp";
  File.WriteAllText(tmp,text,new UTF8Encoding(false));
  if(File.Exists(path))File.Replace(tmp,path,null);else File.Move(tmp,path);
 }
 void Persist(string path,Dictionary<long,Edit> changes,Rule filter,int position,string origin){
  string next=saved,prior=saved;
  if(prior==null&&File.Exists(Marker)){
   try{prior=json.Deserialize<Session>(File.ReadAllText(Marker)).file;}catch(ArgumentException){}
  }
  if(path!=current||saved==null){
   next=Guid.NewGuid().ToString("N")+".jsonl";
   File.Copy(path,Path.Combine(home,next));
  }
  try{
   Atomic(Marker,json.Serialize(new Session{file=next,changes=changes.Values.ToArray(),filters=filter.conditions,position=position,original=origin}));
  }catch(Exception ex){
   if(next!=saved)File.Delete(Path.Combine(home,next));
   throw new IOException("無法寫入自動存檔，這次變更未套用。請確認磁碟空間與權限。"+home+"  "+ex.Message);
  }
  saved=next;
  Guid former;
  if(prior!=null&&prior!=next&&Guid.TryParseExact(Path.GetFileNameWithoutExtension(prior),"N",out former)&&prior==former.ToString("N")+".jsonl"){
   try{File.Delete(Path.Combine(home,prior));}catch(IOException){}catch(UnauthorizedAccessException){}
  }
 }
 bool ReplaceSession(){
  return !File.Exists(Marker)||MessageBox.Show("匯入成功後會取代上次自動存檔。需要留存的資料請先完整備份。","取代工作進度？",MessageBoxButtons.OKCancel)==DialogResult.OK;
 }
 void Resume(){
  if(!File.Exists(Marker))throw new Exception("尚無自動存檔");
  var state=json.Deserialize<Session>(File.ReadAllText(Marker));
  Guid id;
  if(!Guid.TryParseExact(Path.GetFileNameWithoutExtension(state.file),"N",out id)||state.file!=id.ToString("N")+".jsonl")throw new Exception("存檔名稱錯誤");
  var map=state.changes.ToDictionary(e=>e.Key);
  LoadView(NewFile(),new Rule{conditions=state.filters},Read(Path.Combine(home,state.file)),false,map,state.position,state.original);
 }
 IEnumerable<object[]> Rows(string path,Dictionary<long,Edit> changes){
  int i=-1;
  foreach(var row in Read(path)){
   if(++i>0&&changes.Count>0){
    for(int j=0;j<row.Length;j++){
     Edit e;if(changes.TryGetValue(Key(i,j),out e))row[j]=e.value;
    }
   }
   yield return row;
  }
 }
 bool VisibleRow(int i){return i==0||ids.BinarySearch(i)>=0;}
 int Position(){return grid.CurrentCell==null?0:grid.CurrentCell.RowIndex;}
 void Commit(List<Edit> list){
  if(busy||current==null)throw new Exception("目前無法編輯");
  var next=new Dictionary<long,Edit>(edits);
  foreach(var item in list)next[item.Key]=item;
  if(next.Count>50000)throw new Exception("累計編輯超過五萬格，請先完整備份並還原，或使用批次分類");
  Persist(current,next,active,Position(),original);
  previous=edits;edits=next;grid.Invalidate();timer.Stop();timer.Start();
  dirtyFilter|=active.conditions!=null;
  status.Text=Summary();
  if(grid.CurrentCell!=null)detail.Text=grid.CurrentCell.OwningColumn.HeaderText+"   │   "+Cell(Position(),grid.CurrentCell.ColumnIndex);
 }
 void Undo(){
  if(previous!=null){
   Persist(current,previous,active,Position(),original);
   var old=edits;edits=previous;previous=old;grid.Invalidate();Stats();status.Text=Summary();if(grid.CurrentCell!=null)detail.Text=grid.CurrentCell.OwningColumn.HeaderText+"   │   "+Cell(Position(),grid.CurrentCell.ColumnIndex);
  }else if(undo!=null)LoadView(undo,new Rule(),null,true,undoEdits,0,undoOrigin);
 }
 Dictionary<long,Edit> undoEdits;
 string undoOrigin;
 Edit Change(int row,int col,string text){
  if(text.Length>32767)throw new Exception("超過 Excel 儲存格文字長度");
  object v=text;
  if(text=="")v=null;
  else if(text.StartsWith("'"))v=text.Substring(1);
  else if(Numeric(row,col)){
   decimal d;if(!decimal.TryParse(text,out d))throw new Exception("數值格式錯誤，文字請加前導單引號");
   v=d;
  }
  return new Edit{row=ids[row],col=col,value=v};
 }
 bool Numeric(int row,int col){
  Edit e;
  if(edits.TryGetValue(Key(ids[row],col),out e))return e.value!=null&&!(e.value is string||e.value is bool);
  return Raw(row,col)[0]=='N';
 }
 List<Edit> ParsePaste(string text,int row,int display){
  var cols=grid.Columns.Cast<DataGridViewColumn>().OrderBy(c=>c.DisplayIndex).ToArray();
  var list=new List<Edit>();
  var parts=new List<string>();var item=new StringBuilder();bool quoted=false;
  text=text.Replace("\r\n","\n").Replace('\r','\n');
  if(!text.EndsWith("\n"))text+="\n";
  for(int i=0;i<text.Length;i++){
   char ch=text[i];
   if(ch=='"'&&quoted){
    if(i+1<text.Length&&text[i+1]=='"'){item.Append('"');i++;}
    else quoted=false;
   }else if(ch=='"'&&!quoted&&item.Length==0)quoted=true;
   else if(!quoted&&(ch=='\t'||ch=='\n')){
    parts.Add(item.ToString());item.Clear();
    if(ch=='\n'){
     if(row>=hits||display+parts.Count>cols.Length)throw new Exception("貼上範圍超出目前結果，未修改");
     for(int j=0;j<parts.Count;j++)list.Add(Change(row,cols[display+j].Index,parts[j]));
     if(list.Count>50000)throw new Exception("請分批貼上");
     row++;parts.Clear();
    }
   }else item.Append(ch);
  }
  if(quoted)throw new Exception("引號未成對");
  return list;
 }
 void Paste(){
  if(grid.CurrentCell==null||!Clipboard.ContainsText())return;
  var list=ParsePaste(Clipboard.GetText(),Position(),grid.CurrentCell.OwningColumn.DisplayIndex);
  if(list.Count>0&&MessageBox.Show("依顯示順序覆寫 "+list.Count+" 格，略過隱藏列。","貼上",MessageBoxButtons.OKCancel)==DialogResult.OK)Commit(list);
 }
 void Stats(){
  timer.Stop();if(busy||reader==null)return;
  decimal sum=0;int n=0;
  try{
   foreach(DataGridViewCell c in grid.SelectedCells){
    decimal d;
    if(Numeric(c.RowIndex,c.ColumnIndex)&&decimal.TryParse(Cell(c.RowIndex,c.ColumnIndex),out d)){sum+=d;n++;}
   }
   stats.Text=String.Format("選取 {0:N0} 格     數值 {1:N0} 筆     加總 {2:#,##0.########}     平均 {3}",grid.SelectedCells.Count,n,sum,n==0?"—":(sum/n).ToString("#,##0.########"));
  }catch(OverflowException){stats.Text="超出可統計範圍";}
 }
 string Summary(){
  var rules=active.conditions??new Rule[0];
  return String.Format("符合 {0:N0} / {1:N0} 筆   ·   已自動儲存   ",hits,total)+(dirtyFilter?"已保留編輯前的可見列，按重新篩選更新   ":"")+String.Join("  且  ",rules.Select(r=>grid.Columns[r.field].HeaderText+" "+(r.values!=null?r.values.Length+" 個值":op.Items[r.op]+" "+r.term)));
 }
 void Filter(Rule r){
  Require();
  var all=(active.conditions??new Rule[0]).Where(x=>x.field!=r.field).ToList();
  if(r.op!=0||r.values!=null)all.Add(r);
  LoadView(current,new Rule{conditions=all.Count==0?null:all.ToArray()},null,false);
 }
 void Dropdown(int col){
  if(busy||current==null)return;
  field.SelectedIndex=col;
  var menu=new ContextMenuStrip();
  menu.Items.Add("清除此欄篩選",null,(s,e)=>Filter(new Rule{field=col}));
  menu.Items.Add("勾選欄位值…",null,(s,e)=>Choices(col));
  for(int i=1;i<op.Items.Count;i++){
   int k=i;
   menu.Items.Add(op.Items[k].ToString(),null,(s,e)=>{
    op.SelectedIndex=k;
    if(k==4)Filter(new Rule{field=col,op=k});
    else{term.Focus();term.SelectAll();}
   });
  }
  menu.Closed+=(s,e)=>BeginInvoke(new Action(menu.Dispose));
  menu.Show(Cursor.Position);
 }
 void Choices(int col){
  var values=new HashSet<string>();
  var others=(active.conditions??new Rule[0]).Where(x=>x.field!=col).ToArray();
  Run(()=>{
   foreach(var row in Rows(current,edits).Skip(1)){
    if(others.All(r=>r.Match(row)))values.Add(Convert.ToString(row[col]));
    if(values.Count>5000)throw new Exception("不同值超過 5,000 個，請改用包含或開始於");
   }
  },()=>{
   status.Text=Summary();
   using(var dialog=new Form{Text=grid.Columns[col].HeaderText,Size=new Size(390,470),StartPosition=FormStartPosition.CenterParent}){
    var list=new CheckedListBox{Dock=DockStyle.Fill,CheckOnClick=true,HorizontalScrollbar=true};
    var ok=new Button{Text="套用勾選",Dock=DockStyle.Bottom,Height=35,DialogResult=DialogResult.OK};
    var old=(active.conditions??new Rule[0]).FirstOrDefault(x=>x.field==col);
    var sorted=values.OrderBy(x=>x).ToArray();
    foreach(string v in sorted)list.Items.Add(v==""?"（空白）":v,old!=null&&old.values!=null&&old.values.Contains(v));
    dialog.Controls.Add(list);dialog.Controls.Add(ok);
    if(dialog.ShowDialog(this)==DialogResult.OK&&list.CheckedIndices.Count>0)
     Filter(new Rule{field=col,values=list.CheckedIndices.Cast<int>().Select(i=>sorted[i]).ToArray()});
   }
  });
 }
 void Freeze(bool on){
  var c=grid.CurrentCell;if(c==null)return;
  var cols=grid.Columns.Cast<DataGridViewColumn>().OrderBy(x=>x.DisplayIndex).ToArray();
  int end=on?c.OwningColumn.DisplayIndex:-1;
  if(cols.Take(end+1).Sum(x=>x.Width)>grid.ClientSize.Width-grid.RowHeadersWidth-120){MessageBox.Show("請保留可捲動欄位空間");return;}
  foreach(var x in cols.Reverse())x.Frozen=false;
  foreach(var x in cols.Take(end+1))x.Frozen=true;
 }
 class Rule{
  public string[] values;
  HashSet<string> lookup;
  public Rule[] conditions;
  [System.Web.Script.Serialization.ScriptIgnore] public Func<int,bool> visible;

  public int field,op,a,b,math;
  public string term,name,label;
  public bool Match(object[] r){
   if(conditions!=null)return conditions.All(x=>x.Match(r));
   string s=Convert.ToString(r[field]);
   if(values!=null)return (lookup??(lookup=new HashSet<string>(values))).Contains(s);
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
    bool hit=n>0&&(visible==null?Match(r):visible((int)n));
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
 sealed class Grid:DataGridView{
  public void CheckMove(Keys key,int row,int col,int count){
   CurrentCell=this[2,3];ClearSelection();CurrentCell.Selected=true;
   ProcessDataGridViewKey(new KeyEventArgs(key));
   if(CurrentCell.RowIndex!=row||CurrentCell.ColumnIndex!=col||SelectedCells.Count!=count)
    throw new Exception(key+" got "+CurrentCell.RowIndex+","+CurrentCell.ColumnIndex+","+SelectedCells.Count);
  }
  public Grid(){
   DoubleBuffered=true;VirtualMode=true;AllowUserToOrderColumns=true;
   AllowUserToResizeRows=false;AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.None;
   ColumnHeadersHeightSizeMode=DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
   ColumnHeadersHeight=30;RowTemplate.Height=25;
   EnableHeadersVisualStyles=false;ColumnHeadersDefaultCellStyle.BackColor=Color.FromArgb(222,237,240);
   GridColor=Color.FromArgb(218,226,230);
  }
  protected override void OnRowPostPaint(DataGridViewRowPostPaintEventArgs e){
   base.OnRowPostPaint(e);
   TextRenderer.DrawText(e.Graphics,(e.RowIndex+1).ToString("N0"),Font,
    new Rectangle(2,e.RowBounds.Y,RowHeadersWidth-7,e.RowBounds.Height),Color.DimGray,
    TextFormatFlags.Right|TextFormatFlags.VerticalCenter|TextFormatFlags.NoPadding);
  }
 }
 Grid grid=new Grid{Dock=DockStyle.Fill,ReadOnly=true,AllowUserToAddRows=false,BackgroundColor=Color.White,RowHeadersWidth=80};
 FlowLayoutPanel panel=new FlowLayoutPanel{Dock=DockStyle.Top,AutoSize=true,FlowDirection=FlowDirection.TopDown,WrapContents=false};
 FlowLayoutPanel line;
 string input,current,undo,view;
 List<long> pages=new List<long>();long hits,total;bool busy;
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
 void Error(Exception ex){if(testing){Console.WriteLine(ex);Environment.Exit(1);}status.Text="操作失敗，請確認存檔與資料";MessageBox.Show(ex.Message,"請確認資料");}
 void Progress(long n){BeginInvoke(new Action(()=>status.Text="處理中  "+n.ToString("N0")+" 筆"));}
 async void Run(Action work,Action done){
  busy=true;grid.Enabled=false;tabs.Enabled=false;status.Text="處理中…";
  try{await Task.Run(work);done();}catch(Exception e){Error(e);}finally{busy=false;grid.Enabled=true;tabs.Enabled=true;timer.Start();}
 }
 const int Block=32;
 BinaryReader reader;
 Dictionary<int,string[][]> cache=new Dictionary<int,string[][]>();
 Queue<int> order=new Queue<int>();
 NumericUpDown jump=new NumericUpDown{Width=105,Minimum=1,Maximum=Int32.MaxValue,ThousandsSeparator=true};
 Label detail=new Label{Dock=DockStyle.Top,Height=29,AutoEllipsis=true,BackColor=Color.White,Padding=new Padding(6,4,0,0)};
 string Cell(int row,int col){
  if(reader==null||row<0||row>=hits||col<0)return "";
  Edit e;if(edits.TryGetValue(Key(ids[row],col),out e))return Convert.ToString(e.value);
  return Raw(row,col).Substring(1);
 }
 string Raw(int row,int col){
  if(reader==null||row<0||row>=hits||col<0)return "";
  int key=row/Block;
  string[][] block;
  if(!cache.TryGetValue(key,out block)){
   block=ReadBlock(reader,key,grid.ColumnCount);
   if(order.Count>=8)cache.Remove(order.Dequeue());
   cache.Add(key,block);order.Enqueue(key);
  }
  return block[row%Block][col];
 }
 void Go(int row){
  if(hits==0)return;
  row=Math.Max(0,Math.Min((int)hits-1,row));
  grid.FirstDisplayedScrollingRowIndex=row;
  grid.CurrentCell=grid[grid.CurrentCell==null?0:grid.CurrentCell.ColumnIndex,row];
  grid.Focus();
 }
 static int WidthFor(string title){
  string s=title.Replace(" ","").Replace("　","");
  if(s=="摘要"||s.Contains("備註"))return 360;
  if(s=="月"||s=="日"||s=="年份"||s=="種類")return 60;
  if(s.Contains("傳票"))return 140;
  if(s.Contains("用途")||s.Contains("計畫別"))return 180;
  return 108;
 }
 void Require(){if(current==null)throw new Exception("請先匯入資料");}
 void LoadView(string path,Rule filter,IEnumerable<object[]> source,bool back,Dictionary<long,Edit> restored=null,int pos=0,string origin=null){
  var map=restored??(path==current?edits:new Dictionary<long,Edit>());
  var visible=new List<int>();
  if(path==current)origin=original;
  string temp=NewFile();var offsets=new List<long>();long h=0,t=0;object[] cols=null;
  Run(()=>{
   try{
   if(source!=null)Save(path,source,Progress);
   using(var f=new BinaryWriter(new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None,65536))){
    foreach(var r in Rows(path,map)){
     if(cols==null){cols=r;continue;}
     if(++t%5000==0)Progress(t);
     if(!filter.Match(r))continue;
     visible.Add((int)t);
     if(h++%Block==0)offsets.Add(f.BaseStream.Position);
     foreach(object v in r)f.Write((v==null||v is string||v is bool?"T":"N")+Convert.ToString(v));
    }
   }
   Persist(path,map,filter,pos,origin);
   }catch{File.Delete(temp);if(source!=null)File.Delete(path);throw;}
  },()=>{
   grid.RowCount=0;detail.Text="";
   if(reader!=null)reader.Dispose();
   reader=null;cache.Clear();order.Clear();
   if(path!=current){
    if(!back&&undo!=null)File.Delete(undo);
    undoEdits=edits;undoOrigin=original;previous=null;
    undo=current;current=path;
    var widths=grid.Columns.Cast<DataGridViewColumn>().ToDictionary(c=>c.HeaderText,c=>c.Width);
    grid.Columns.Clear();
    foreach(string c in cols){int i=grid.Columns.Add("c"+grid.Columns.Count,c);grid.Columns[i].Width=widths.ContainsKey(c)?widths[c]:WidthFor(c);grid.Columns[i].SortMode=DataGridViewColumnSortMode.NotSortable;}
    foreach(var c in new[]{field,a,b}){int old=c.SelectedIndex;c.Items.Clear();c.Items.AddRange(cols);c.SelectedIndex=Math.Max(0,Math.Min(old,cols.Length-1));}
    scope.Items.Clear();scope.Items.Add("全部欄位");scope.Items.AddRange(cols);scope.SelectedIndex=0;
    op.SelectedIndex=0;term.Clear();
   }
   if(view!=null)File.Delete(view);
   original=origin;ids=visible;edits=map;dirtyFilter=false;
   view=temp;active=filter;pages=offsets;hits=h;total=t;reader=new BinaryReader(File.OpenRead(view));
   jump.Maximum=Math.Max(1,hits);jump.Value=1;
   grid.RowCount=(int)hits;
   if(pos>0)Go(pos);
   status.Text=Summary();
   foreach(DataGridViewColumn c in grid.Columns)c.HeaderCell.Style.BackColor=(filter.conditions??new Rule[0]).Any(r=>r.field==c.Index)?Color.LightSeaGreen:Color.FromArgb(222,237,240);
  });
 }
 void Output(bool backup,bool selected){
  Require();
  var dlg=new SaveFileDialog{Filter=backup?"完整備份|*.jsonl":"Excel|*.xlsx",FileName=backup?"完整備份":selected?"篩選結果":"整理結果"};
  if(dlg.ShowDialog()!=DialogResult.OK)return;
  string dest=dlg.FileName,tmp=dest+"."+Guid.NewGuid()+".tmp";
  if(String.Equals(dest,original,StringComparison.OrdinalIgnoreCase)||String.Equals(dest,input,StringComparison.OrdinalIgnoreCase))throw new Exception("請另存新檔");
  Run(()=>{
   try{
    if(backup)Save(tmp,Rows(current,edits),Progress);
    else Export(tmp,Rows(current,edits).Where((r,i)=>!selected||VisibleRow(i)),Progress);
    if(File.Exists(dest))File.Replace(tmp,dest,null);else File.Move(tmp,dest);
   }finally{File.Delete(tmp);}
  },()=>status.Text="已儲存 "+dest);
 }
 static readonly string[][] Guide={
  new[]{"AI 協作中心","匯出 → 回傳 → 預覽","只分享勾選欄位，套用前檢查差異，已有值一律保留"},
  new[]{"主視窗","F1","開啟快捷鍵說明"},
  new[]{"主視窗","Ctrl + F","切換至查詢，選取查詢框中的文字"},
  new[]{"查詢","F3 ／ Shift + F3","找下一個 ／ 上一個。沒有關鍵字時開啟查詢框"},
  new[]{"查詢框","Enter ／ Shift + Enter","找下一個 ／ 上一個，只查目前顯示的列"},
  new[]{"查詢中","Esc","停止尋找，保留原篩選條件"},
  new[]{"資料表","Ctrl + C ／ Ctrl + Insert","複製選取內容，不含欄名"},
  new[]{"資料表","Ctrl + V","從目前格貼上，依顯示欄序寫入，略過隱藏列"},
  new[]{"資料表","Ctrl + Z","切換最近一次修改的復原與重做"},
  new[]{"前往第幾筆","Enter","在「編輯與檢視」輸入筆數後跳至該筆"},
  new[]{"資料表","↑ ↓ ← →","往指定方向移動一格"},
  new[]{"資料表","Tab ／ Shift + Tab","移至下一格 ／ 上一格，行尾會換列"},
  new[]{"資料表","Enter ／ Shift + Enter","往下 ／ 往上移動一列"},
  new[]{"資料表","Home ／ End","移至這一列的第一欄 ／ 最後一欄"},
  new[]{"資料表","Ctrl + Home ／ Ctrl + End","移至表格左上角 ／ 右下角"},
  new[]{"資料表","Ctrl + 方向鍵","移至該方向的表格邊界"},
  new[]{"資料表","Page Up ／ Page Down","往上 ／ 往下移動一個畫面的列數"},
  new[]{"資料表","Shift + 方向鍵","延伸選取範圍，底部顯示數值統計"},
  new[]{"資料表","Shift + Home ／ End","延伸選取至本列開頭 ／ 結尾"},
  new[]{"資料表","Shift + Page Up ／ Page Down","向上 ／ 向下延伸選取一頁"},
  new[]{"資料表","Ctrl + Shift + 方向鍵","延伸選取至該方向的表格邊界"},
  new[]{"資料表","Ctrl + Shift + Home ／ End","延伸選取至左上角 ／ 右下角"},
  new[]{"資料表","Ctrl + A","選取目前結果的全部儲存格，大表可能較慢"},
  new[]{"文字輸入框","Ctrl + A ／ Ctrl + X","全選文字 ／ 剪下選取文字"},
  new[]{"文字輸入框","Ctrl + C ／ Ctrl + V","複製 ／ 貼上文字，只影響輸入框"},
  new[]{"文字輸入框","Ctrl + Z","復原文字輸入框中的修改"},
  new[]{"下拉選單","Alt + ↓ ／ F4","展開或收合選單"},
  new[]{"欄位值清單","空白鍵","勾選或取消勾選目前的項目"},
  new[]{"工具列","Tab ／ Shift + Tab","移至下一個 ／ 上一個控制項"},
  new[]{"按鈕","空白鍵","執行目前取得焦點的按鈕"},
  new[]{"視窗","Alt + F4","關閉目前視窗。主程式處理資料時無法關閉"},
  new[]{"說明視窗","Esc","關閉說明，回到原來的工作位置"},
  new[]{"滑鼠操作","雙擊儲存格","開啟單格編輯視窗"},
  new[]{"滑鼠操作","拖曳 ／ Shift + 點選","框選多格 ／ 延伸選取到指定格"},
  new[]{"滑鼠操作","Ctrl + 點選","逐格加入選取範圍或取消選取"},
  new[]{"滑鼠操作","點欄名 ／ 拖曳欄名","開啟篩選 ／ 調整欄位顯示順序"}
 };
 Button helpButton=new Button{Text="說明   F1",Dock=DockStyle.Right,Width=108,BackColor=Color.FromArgb(20,93,105),ForeColor=Color.White,FlatStyle=FlatStyle.Flat};
 void ShowGuide(){
  using(var box=new Form{Text="說明  ·  Ledger Stream",Font=Font,StartPosition=FormStartPosition.CenterParent,
   ClientSize=new Size(865,575),MinimumSize=new Size(560,340),ShowInTaskbar=false,BackColor=Color.White,Padding=new Padding(14)}){
   var top=new Panel{Dock=DockStyle.Top,Height=46};
   var search=new TextBox{Dock=DockStyle.Right,Width=255};
   var title=new Label{Dock=DockStyle.Fill,Text="快捷鍵與滑鼠操作",ForeColor=Color.Teal,AutoEllipsis=true};
   var prompt=new Label{Dock=DockStyle.Right,Width=95,Text="搜尋說明",TextAlign=ContentAlignment.TopCenter};
   top.Controls.Add(title);top.Controls.Add(prompt);top.Controls.Add(search);
   var list=new DataGridView{Dock=DockStyle.Fill,ReadOnly=true,RowHeadersVisible=false,AllowUserToAddRows=false,AllowUserToDeleteRows=false,
    AllowUserToResizeRows=false,AutoSizeRowsMode=DataGridViewAutoSizeRowsMode.AllCells,AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,
    BackgroundColor=Color.White,BorderStyle=BorderStyle.None,CellBorderStyle=DataGridViewCellBorderStyle.SingleHorizontal,
    GridColor=Color.FromArgb(224,233,235),SelectionMode=DataGridViewSelectionMode.FullRowSelect,MultiSelect=false,EnableHeadersVisualStyles=false};
   list.ColumnHeadersDefaultCellStyle.BackColor=Color.FromArgb(222,237,240);
   list.ColumnHeadersHeight=31;
   list.DefaultCellStyle.WrapMode=DataGridViewTriState.True;
   list.DefaultCellStyle.Padding=new Padding(5,6,3,6);
   list.DefaultCellStyle.SelectionBackColor=Color.FromArgb(12,117,126);
   list.AlternatingRowsDefaultCellStyle.BackColor=Color.FromArgb(245,249,249);
   list.Columns.Add("where","使用位置");list.Columns.Add("key","按鍵或操作");list.Columns.Add("action","功能");
   foreach(DataGridViewColumn c in list.Columns){c.SortMode=DataGridViewColumnSortMode.NotSortable;c.FillWeight=new[]{17,33,50}[c.Index];}
   Action refresh=()=>{
    list.Rows.Clear();
    string term=search.Text.Replace(" ","");
    foreach(var item in Guide)if(String.Join(" ",item).Replace(" ","").IndexOf(term,StringComparison.OrdinalIgnoreCase)>=0)list.Rows.Add(item);
    title.Text=list.Rows.Count==0?"找不到符合的操作":"快捷鍵與滑鼠操作   ·   "+list.Rows.Count+" 項";
    list.ClearSelection();
   };
   var bottom=new Panel{Dock=DockStyle.Bottom,Height=44,Padding=new Padding(0,9,0,0)};
   var close=new Button{Text="關閉   Esc",DialogResult=DialogResult.Cancel,Dock=DockStyle.Right,Width=112};
   bottom.Controls.Add(new Label{Text="請先點選對應的表格或輸入框，再使用快捷鍵。",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,AutoEllipsis=true});
   bottom.Controls.Add(close);
   box.Controls.Add(list);box.Controls.Add(top);box.Controls.Add(bottom);box.CancelButton=close;
   search.TextChanged+=(s,e)=>refresh();refresh();box.ActiveControl=search;
   if(testing)box.Shown+=(s,e)=>box.BeginInvoke(new Action(()=>{
    bool ok=list.Rows.Count==Guide.Length;
    search.Text="ctrl+f";ok&=list.Rows.Count==1;
    search.Text="復原";ok&=list.Rows.Count>=2;
    search.Clear();ok&=list.Rows.Count==Guide.Length;
    box.DialogResult=ok?DialogResult.OK:DialogResult.Abort;
   }));
   var result=box.ShowDialog(this);
   if(testing&&result!=DialogResult.OK)throw new Exception("help search");
  }
 }
 TabControl tabs;
 TabPage searchTab;
 TextBox query=new TextBox{Width=210};
 ComboBox scope=Box("全部欄位");
 CheckBox exact=new CheckBox{Text="完全相符",AutoSize=true};
 volatile bool cancelled;
 bool finding;
 protected override bool ProcessCmdKey(ref Message msg,Keys key){
  if(key==(Keys.Shift|Keys.Enter)&&grid.Focused&&grid.CurrentCell!=null){
   int row=Math.Max(0,Position()-1);
   grid.CurrentCell=grid[grid.CurrentCell.ColumnIndex,row];return true;
  }
  if(key==Keys.F1){ShowGuide();return true;}
  if(key==Keys.Escape&&finding){cancelled=true;return true;}
  if(!busy&&(key==(Keys.Control|Keys.F)||key==Keys.F3||key==(Keys.Shift|Keys.F3))){
   tabs.SelectedTab=searchTab;
   if(key==(Keys.Control|Keys.F)||query.Text.Length==0){query.Focus();query.SelectAll();}
   else FindNext((key&Keys.Shift)!=0);
   return true;
  }
  return base.ProcessCmdKey(ref msg,key);
 }
 string[][] ReadBlock(BinaryReader source,int key,int width){
  source.BaseStream.Position=pages[key];
  var block=new string[Math.Min(Block,hits-key*Block)][];
  for(int i=0;i<block.Length;i++){
   var values=new string[width];
   for(int j=0;j<width;j++)values[j]=source.ReadString();
   block[i]=values;
  }
  return block;
 }
 long Locate(string term,bool whole,int[] cols,int width,long start,int step){
  long count=hits*cols.Length;
  int loaded=-1;string[][] data=null;
  using(var source=new BinaryReader(File.OpenRead(view))){
   for(long n=0;n<count;n++){
    if(cancelled)return -1;
    long index=(start+n*step+count)%count;
    int row=(int)(index/cols.Length),col=cols[index%cols.Length];
    int key=row/Block;
    if(loaded!=key){data=ReadBlock(source,key,width);loaded=key;}
    Edit e;
    string value=edits.TryGetValue(Key(ids[row],col),out e)?Convert.ToString(e.value):data[row%Block][col].Substring(1);
    if(whole?String.Equals(value,term,StringComparison.OrdinalIgnoreCase):value.IndexOf(term,StringComparison.OrdinalIgnoreCase)>=0)return index;
   }
  }
  return -1;
 }
 void FindNext(bool reverse){
  if(busy)return;
  if(hits==0){status.Text="目前沒有可查詢的資料";return;}
  string text=query.Text;
  if(text.Length==0){query.Focus();status.Text="請輸入查詢文字";return;}
  int width=grid.ColumnCount,step=reverse?-1:1;
  var cols=scope.SelectedIndex>0?new[]{scope.SelectedIndex-1}:grid.Columns.Cast<DataGridViewColumn>().OrderBy(c=>c.DisplayIndex).Select(c=>c.Index).ToArray();
  int pos=grid.CurrentCell==null?-1:Array.IndexOf(cols,grid.CurrentCell.ColumnIndex);
  long start=(long)Position()*cols.Length+(pos<0?0:pos+step);
  bool whole=exact.Checked;long result=-1;
  cancelled=false;finding=true;
  Run(()=>{try{result=Locate(text,whole,cols,width,start,step);}finally{finding=false;}},()=>{
   if(result<0){status.Text=(cancelled?"已取消查詢":"目前範圍找不到「"+text+"」")+"   ·   "+Summary();return;}
   int row=(int)(result/cols.Length),col=cols[result%cols.Length];
   grid.ClearSelection();
   grid.CurrentCell=grid[col,row];grid.CurrentCell.Selected=true;
   grid.FirstDisplayedScrollingRowIndex=Math.Max(0,row-3);
   status.Text=String.Format("找到第 {0:N0} 筆   ·   {1}   ·   F3 下一個，Shift+F3 上一個     ",row+1,grid.Columns[col].HeaderText)+Summary();
  });
  if(busy)status.Text="查詢目前顯示的資料中… 按 Esc 取消";
 }
 Ledger(){
  Text="Ledger Stream 2.4   /   大量資料工作台";Font=new Font("Microsoft JhengHei UI",10);Width=1200;Height=780;MinimumSize=new Size(1020,500);
  BackColor=Color.FromArgb(243,247,249);
  status.Height=29;status.Padding=new Padding(8,4,0,0);
  Controls.Add(grid);Controls.Add(stats);
  grid.SelectionMode=DataGridViewSelectionMode.CellSelect;
  grid.ClipboardCopyMode=DataGridViewClipboardCopyMode.EnableWithoutHeaderText;
  grid.DefaultCellStyle.SelectionBackColor=Color.FromArgb(12,117,126);
  grid.SelectionChanged+=(s,e)=>{timer.Stop();timer.Start();};
  timer.Tick+=(s,e)=>Stats();
  grid.CellDoubleClick+=(s,e)=>{
   if(e.RowIndex<0||e.ColumnIndex<0||busy)return;
   using(var box=new Form{Text="編輯  ·  "+grid.Columns[e.ColumnIndex].HeaderText,Size=new Size(520,175),StartPosition=FormStartPosition.CenterParent}){
    var inputBox=new TextBox{Dock=DockStyle.Fill,Multiline=true,Text=Cell(e.RowIndex,e.ColumnIndex),Font=Font};
    var ok=new Button{Dock=DockStyle.Bottom,Text="儲存變更",Height=36,DialogResult=DialogResult.OK};
    box.Controls.Add(inputBox);box.Controls.Add(ok);box.AcceptButton=ok;
    if(box.ShowDialog(this)==DialogResult.OK)try{Commit(new List<Edit>{Change(e.RowIndex,e.ColumnIndex,inputBox.Text)});}catch(Exception ex){Error(ex);}
   }
  };
  grid.KeyDown+=(s,e)=>{
   if(!e.Control||busy)return;
   try{
    if(e.KeyCode==Keys.V){e.SuppressKeyPress=true;Paste();}
    if(e.KeyCode==Keys.Z){e.SuppressKeyPress=true;Undo();}
   }catch(Exception ex){Error(ex);}
  };
  grid.CellPainting+=(s,e)=>{
   if(e.RowIndex!=-1||e.ColumnIndex<0)return;
   e.Paint(e.ClipBounds,DataGridViewPaintParts.All);
   TextRenderer.DrawText(e.Graphics,"▾",Font,new Point(e.CellBounds.Right-19,e.CellBounds.Top+5),Color.Teal);
   e.Handled=true;
  };
  grid.ColumnHeadersDefaultCellStyle.Padding=new Padding(0,0,16,0);
  var detailBar=new Panel{Dock=DockStyle.Top,Height=33,BackColor=Color.White};
  detail.Dock=DockStyle.Fill;
  detailBar.Controls.Add(detail);detailBar.Controls.Add(helpButton);Controls.Add(detailBar);
  helpButton.Click+=(s,e)=>ShowGuide();
  grid.CellValueNeeded+=(s,e)=>e.Value=Cell(e.RowIndex,e.ColumnIndex);
  grid.CurrentCellChanged+=(s,e)=>{
   var c=grid.CurrentCell;
   if(c!=null)detail.Text=grid.Columns[c.ColumnIndex].HeaderText+"   │   "+Cell(c.RowIndex,c.ColumnIndex);
  };

  Disposed+=(s,e)=>{timer.Dispose();if(reader!=null)reader.Dispose();};
  Controls.Add(panel);Controls.Add(status);
  grid.AlternatingRowsDefaultCellStyle.BackColor=Color.FromArgb(239,247,247);
  tabs=new TabControl{Dock=DockStyle.Top,Height=87,SizeMode=TabSizeMode.Fixed,ItemSize=new Size(118,30)};
  Controls.Remove(panel);Controls.Add(tabs);
  Action<string> tab=title=>{
   var page=new TabPage(title){BackColor=BackColor,AutoScroll=true};
   tabs.TabPages.Add(page);
   panel=new FlowLayoutPanel{Dock=DockStyle.Top,AutoSize=true,WrapContents=false,Padding=new Padding(4)};
   page.Controls.Add(panel);
  };
  tab("檔案與接續");
  Line("工作表",sheet,"標題列",header);
  Button("選擇 XLSX",()=>{
   var d=new OpenFileDialog{Filter="Excel|*.xlsx"};if(d.ShowDialog()!=DialogResult.OK)return;
   using(var z=ZipFile.OpenRead(d.FileName)){
    var names=Sheets(z).Keys.ToArray();if(names.Length==0)throw new Exception("找不到工作表");
    input=d.FileName;sheet.Items.Clear();sheet.Items.AddRange(names);sheet.SelectedIndex=0;status.Text=input+"   請確認工作表並按匯入";
   }
  });
  Button("匯入",()=>{if(sheet.SelectedIndex<0)throw new Exception("請選擇 XLSX");if(!ReplaceSession())return;LoadView(NewFile(),new Rule(),Excel(input,sheet.Text,(int)header.Value),false,null,0,input);});
  Button("還原 JSONL",()=>{
   var d=new OpenFileDialog{Filter="完整備份|*.jsonl"};if(d.ShowDialog()==DialogResult.OK&&ReplaceSession())LoadView(NewFile(),new Rule(),Read(d.FileName),false);
  });
  Button("接續上次",Resume);
  tab("篩選");
  var filterTab=tabs.TabPages[1];
  grid.ColumnHeaderMouseClick+=(s,e)=>{if(e.ColumnIndex>=0){tabs.SelectedTab=filterTab;Dropdown(e.ColumnIndex);}};
  Line("條件",field,op,term);
  Button("套用篩選",()=>{
   Require();decimal val;
   if(op.SelectedIndex>=5&&!decimal.TryParse(term.Text,out val))throw new Exception("請輸入數字");
   Filter(new Rule{field=field.SelectedIndex,op=op.SelectedIndex,term=term.Text});
  });
  Button("重新篩選",()=>{Require();LoadView(current,active,null,false);});
  Button("全部清除",()=>{Require();op.SelectedIndex=0;term.Clear();LoadView(current,new Rule(),null,false);});
  tab("查詢  Ctrl+F");searchTab=tabs.TabPages[tabs.TabPages.Count-1];
  Line("目前顯示列",scope,query,exact);
  Button("上一個",()=>FindNext(true));Button("下一個",()=>FindNext(false));
  query.KeyDown+=(s,e)=>{if(e.KeyCode==Keys.Enter){e.SuppressKeyPress=true;FindNext(e.Shift);}};
  tab("批次分類與計算");
  Line("寫入欄名",name,math,label,a,b);
  Action toggle=()=>{label.Visible=math.SelectedIndex==0;a.Visible=b.Visible=math.SelectedIndex!=0;};math.SelectedIndexChanged+=(s,e)=>toggle();toggle();
  Button("套用至符合列",()=>{
   Require();if(name.Text.Trim()==""||hits==0)throw new Exception("請輸入欄名並確認符合筆數");
   var r=new Rule{visible=VisibleRow,field=active.field,op=active.op,term=active.term,name=name.Text.Trim(),label=label.Text,math=math.SelectedIndex,a=a.SelectedIndex,b=b.SelectedIndex};
   bool exists=field.Items.Contains(r.name);
   if(!exists&&field.Items.Cast<string>().Any(c=>String.Equals(c,r.name,StringComparison.OrdinalIgnoreCase)))throw new Exception("已有同名欄位，請確認大小寫");
   if(MessageBox.Show((exists?"覆寫":"新增")+r.name+"，依目前顯示結果處理 "+hits+" 筆，完成後清除篩選。","確認批次修改",MessageBoxButtons.OKCancel)!=DialogResult.OK)return;
   LoadView(NewFile(),new Rule(),r.Apply(Rows(current,edits)),false,null,0,original);
  });
  tab("編輯與檢視");
  Line("前往第",jump,"筆");
  Button("復原／重做",Undo);
  Button("貼上",Paste);
  Button("凍結至選取欄",()=>Freeze(true));Button("解除凍結",()=>Freeze(false));
  Button("跳至",()=>Go((int)jump.Value-1));
  jump.KeyDown+=(s,e)=>{if(e.KeyCode==Keys.Enter){Go((int)jump.Value-1);e.SuppressKeyPress=true;}};
  Button("首筆",()=>Go(0));Button("末筆",()=>Go((int)hits-1));
  tab("匯出與備份");Line("另存新檔");
  Button("完整備份",()=>Output(true,false));Button("匯出全部 XLSX",()=>Output(false,false));Button("匯出符合列",()=>Output(false,true));
  status.Text=File.Exists(Marker)?"已有本機進度，按「接續上次」開啟。匯入會取代上次進度。":"請先選擇 XLSX 或還原備份";
  tab("報表中心");Line("報表範本與欄位設定");Button("設計報表",Design);
  tab("AI 協作中心");Line("手動交換");
  Button("① 匯出分析包",ExportAI);Button("② 匯入並預覽",()=>ImportAI(false));Button("重用規則",()=>ImportAI(true));Button("只看待覆核",PendingAI);Button("還原上次 AI 前資料",RestoreAI);
  FormClosing+=(s,e)=>{
   e.Cancel=busy;
   if(!busy&&current!=null)try{Persist(current,edits,active,Position(),original);}catch(Exception ex){Error(ex);e.Cancel=true;}
  };
 }
 static IEnumerable<object[]> Sample(int n){
  yield return new object[]{"編號","摘要","借方","貸方","摘要"};
  for(int i=0;i<n;i++)yield return new object[]{i.ToString("D8"),i%2==0?"租金 & <央北>":"=測試",100.25m,30,true};
 }
 static IEnumerable<object[]> Wide(int n){
  yield return Enumerable.Range(0,22).Select(i=>i==8?"摘 要":"欄"+i).ToArray();
  for(int i=0;i<n;i++){
   object[] row=new object[22];
   for(int j=0;j<22;j++)row[j]=j==8?(object)("新北市 租金及管理費 測試用摘要 "+i):i+j;
   yield return row;
  }
 }
 static void WideTest(int n){
  Application.EnableVisualStyles();
  using(var ui=new Ledger()){
   ui.ShowInTaskbar=false;ui.StartPosition=FormStartPosition.Manual;ui.Location=new Point(-30000,-30000);ui.Show();
   ui.LoadView(NewFile(),new Rule(),Wide(n),false);
   while(ui.busy){Application.DoEvents();System.Threading.Thread.Sleep(10);}
   if(ui.hits!=n||ui.grid.Columns[8].Width!=360)throw new Exception("wide");
   var watch=System.Diagnostics.Stopwatch.StartNew();
   for(int i=0;i<100;i++){
    int row=(int)(i*7919L%n);
    ui.grid.FirstDisplayedScrollingRowIndex=row;
    ui.grid.HorizontalScrollingOffset=i%2==0?0:850;
    ui.grid.Refresh();
    if(ui.Cell(row,21)!=(row+21).ToString())throw new Exception("wide seek");
   }
   Console.WriteLine("PASS wide "+n+" x22, 100 scroll+refresh ms "+watch.ElapsedMilliseconds+" peak MB "+System.Diagnostics.Process.GetCurrentProcess().PeakWorkingSet64/1048576);
   ui.Hide();
  }
 }
 static void Wait(Ledger ui){while(ui.busy){Application.DoEvents();System.Threading.Thread.Sleep(10);}}
 static void Test(int n){
  if(n>0)ReportTest(n);

  if(n<0){WideTest(-n);return;}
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
  if(n>=205){
   Application.EnableVisualStyles();
   using(var ui=new Ledger()){
    ui.ShowInTaskbar=false;ui.StartPosition=FormStartPosition.Manual;ui.Location=new Point(-30000,-30000);ui.Show();
    // Headless tests exercise cell navigation without a native scrollbar window.
    ui.grid.ScrollBars=ScrollBars.None;
    if(!ui.helpButton.Visible||ui.helpButton.Width<80)throw new Exception("help visibility");
    Console.WriteLine("Opening help");
    ui.helpButton.PerformClick();
    Console.WriteLine("Loading view");
    ui.LoadView(p,r,null,false);
    while(ui.busy){Application.DoEvents();System.Threading.Thread.Sleep(10);}
    if(ui.hits!=(n+1)/2||ui.grid.Rows.Count!=ui.hits)throw new Exception("preview");
    Console.WriteLine("Opening designer");
    ui.Design();Console.WriteLine("PASS designer preview");
    ui.grid.CheckMove(Keys.Enter,4,2,1);
    ui.grid.CheckMove(Keys.Tab,3,3,1);
    ui.grid.CheckMove(Keys.Control|Keys.Home,0,0,1);
    ui.grid.CheckMove(Keys.Control|Keys.End,(int)ui.hits-1,4,1);
    ui.grid.CheckMove(Keys.Control|Keys.Right,3,4,1);
    Console.WriteLine("PASS grid navigation");
    ui.Go(100);
    var keyMessage=new Message();
    if(!ui.ProcessCmdKey(ref keyMessage,Keys.F1)||ui.Position()!=100)throw new Exception("F1");
    Console.WriteLine("PASS help button F1 search close position");
    if((string)ui.grid.Rows[100].Cells[0].Value!="00000200")throw new Exception("page");
    ui.Go((int)ui.hits-1);
    if(ui.grid.CurrentCell.RowIndex!=ui.hits-1)throw new Exception("end");
    var watch=System.Diagnostics.Stopwatch.StartNew();
    for(int i=0;i<1000;i++){
     int row=(int)(i*7919L%ui.hits);
     if(ui.Cell(row,0)!=(2*row).ToString("D8"))throw new Exception("seek");
    }
    Console.WriteLine("1000 lookups ms "+watch.ElapsedMilliseconds);
    if(ui.cache.Count>8)throw new Exception("cache");
    ui.LoadView(p,new Rule{conditions=new[]{new Rule{field=1,values=new[]{"租金 & <央北>"}},new Rule{field=2,op=5,term="100"}}},null,false);
    Wait(ui);
    if(ui.hits!=(n+1)/2)throw new Exception("AND");
    ui.Commit(ui.ParsePaste("32.4\t10\r\n42\t20\r\n",0,2));
    var check=ui.Rows(p,ui.edits).Take(4).ToArray();
    if((decimal)check[1][2]!=32.4m||(decimal)check[2][2]!=100.25m||(decimal)check[3][2]!=42m)throw new Exception("paste");
    ui.query.Text="32.4";ui.scope.SelectedIndex=3;ui.exact.Checked=true;
    ui.FindNext(false);Wait(ui);
    if(ui.Position()!=0||ui.grid.CurrentCell.ColumnIndex!=2)throw new Exception("edit find");
    ui.query.Text="100.25";ui.FindNext(true);Wait(ui);
    if(ui.Position()!=ui.hits-1)throw new Exception("previous");
    ui.FindNext(false);Wait(ui);
    if(ui.Position()!=2||ui.hits!=(n+1)/2)throw new Exception("next filtered");
    ui.query.Text="=測試";ui.scope.SelectedIndex=0;ui.FindNext(false);Wait(ui);
    if(ui.Position()!=2||!ui.status.Text.Contains("找不到"))throw new Exception("hidden");
    ui.query.Text="央北";ui.exact.Checked=false;ui.FindNext(false);Wait(ui);
    if(ui.grid.CurrentCell.ColumnIndex!=1||ui.Position()!=3)throw new Exception("contains");
    Console.WriteLine("PASS search edits scope reverse wrap hidden partial");
    ui.Undo();if(ui.Cell(0,2)!="100.25")throw new Exception("undo");ui.Undo();
    ui.Resume();Wait(ui);
    if(ui.hits!=(n+1)/2-2||ui.edits.Count!=4)throw new Exception("restore");
    ui.Go(0);ui.Freeze(true);
    if(!ui.grid.Columns[0].Frozen)throw new Exception("freeze");
    ui.Freeze(false);
    ui.grid.CurrentCell=ui.grid[2,0];ui.Stats();
    if(!ui.stats.Text.Contains("100.25"))throw new Exception("stats");
    ui.grid.Columns[3].DisplayIndex=1;
    var moved=ui.ParsePaste("7\t文字\r\n\t第二筆",0,1);
    if(moved[0].col!=3||moved[1].col!=1||moved[2].value!=null)throw new Exception("column order");
    var batch=new Rule{name="類別",label="租金",visible=ui.VisibleRow};
    string merge=NewFile();
    Save(merge,batch.Apply(ui.Rows(ui.current,ui.edits)),log);
    var first=Read(merge).Take(6).ToArray();
    if(first[1][5]!=null||first[2][5]!=null||(string)first[5][5]!="租金"||Convert.ToDecimal(first[1][2])!=32.4m)throw new Exception("batch visible only");
    Export(NewFile(),Read(merge),log);
    Console.WriteLine("PASS filters paste undo resume freeze stats reordered columns batch export");
   }
  }
  File.AppendAllText(q,"broken");
  try{Read(q).Count();throw new Exception("invalid backup accepted");}catch(Exception e){if(e.Message!="備份筆數錯誤")throw;}
  Console.WriteLine("PASS "+j+" peak MB "+System.Diagnostics.Process.GetCurrentProcess().PeakWorkingSet64/1048576);
 }
 static bool testing;
 [STAThread] static void Main(string[] args){
  dir=Path.Combine(args.Length>0?Path.GetTempPath():dir,Guid.NewGuid().ToString());Directory.CreateDirectory(dir);
  try{
   home=Path.Combine(args.Length>0?dir:Path.GetDirectoryName(dir),"AutosaveV2");Directory.CreateDirectory(home);
   if(args.Length>0){testing=true;
    Application.ThreadException+=(s,e)=>{Console.WriteLine(e.Exception);Environment.Exit(1);};
    var watchdog=new System.Threading.Thread(()=>{System.Threading.Thread.Sleep(120000);Console.WriteLine("Test timeout");Environment.Exit(1);});
    watchdog.IsBackground=true;watchdog.Start();
    try{if(args[0]=="ai"){Application.EnableVisualStyles();AITest(1000);AITest(100000);}else if(args[0]=="reports")ReportTest(100000);else Test(int.Parse(args[0]));}catch(Exception ex){Console.WriteLine(ex);Environment.ExitCode=1;}return;}
   using(var guard=new System.Threading.Mutex(false,"Local\\LedgerStreamV2")){
    try{if(!guard.WaitOne(0)){MessageBox.Show("已開啟工作台");return;}}catch(System.Threading.AbandonedMutexException){}
   Application.EnableVisualStyles();Application.Run(new Ledger());}
  }finally{Directory.Delete(dir,true);}
 }
}
