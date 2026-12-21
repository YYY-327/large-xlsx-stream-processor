using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Drawing;
using System.Windows.Forms;

partial class Ledger {
 // Scratch database only. Values are bound as text; decimal math stays in .NET.
 sealed class Scratch:IDisposable {
  const string Lib="winsqlite3.dll";
  [DllImport(Lib,CallingConvention=CallingConvention.Cdecl,CharSet=CharSet.Unicode,ExactSpelling=true)] static extern int sqlite3_open16(string file,out IntPtr db);
  [DllImport(Lib,CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_close(IntPtr db);
  [DllImport(Lib,CallingConvention=CallingConvention.Cdecl,CharSet=CharSet.Unicode,ExactSpelling=true)] static extern int sqlite3_prepare16_v2(IntPtr db,string sql,int size,out IntPtr statement,IntPtr tail);
  [DllImport(Lib,CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_finalize(IntPtr statement);
  [DllImport(Lib,CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_reset(IntPtr statement);
  [DllImport(Lib,CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_step(IntPtr statement);
  [DllImport(Lib,CallingConvention=CallingConvention.Cdecl,CharSet=CharSet.Unicode,ExactSpelling=true)] static extern int sqlite3_bind_text16(IntPtr statement,int i,string text,int size,IntPtr free);
  [DllImport(Lib,CallingConvention=CallingConvention.Cdecl)] static extern IntPtr sqlite3_column_text16(IntPtr statement,int i);
  [DllImport(Lib,CallingConvention=CallingConvention.Cdecl)] static extern IntPtr sqlite3_errmsg16(IntPtr db);
  IntPtr db;
  string file=NewFile()+".sqlite";
  Dictionary<string,IntPtr> commands=new Dictionary<string,IntPtr>();
  void Check(int code){if(code!=0)throw new Exception("報表資料庫 "+Marshal.PtrToStringUni(sqlite3_errmsg16(db)));}
  public Scratch(){
   try{
    Check(sqlite3_open16(file,out db));
    Exec("pragma cache_size=-8192");Exec("pragma temp_store=file");
    Exec("create table ref(k text primary key,v text) without rowid");
    Exec("create table facts(k text,c text,v text)");
    Exec("begin");
   }catch{Dispose();throw;}
  }
  public IntPtr Command(string sql,params string[] values){
   IntPtr p;
   if(!commands.TryGetValue(sql,out p)){
    Check(sqlite3_prepare16_v2(db,sql,-1,out p,IntPtr.Zero));commands.Add(sql,p);
   }
   sqlite3_reset(p);
   for(int i=0;i<values.Length;i++)Check(sqlite3_bind_text16(p,i+1,values[i],-1,new IntPtr(-1)));
   return p;
  }
  public bool Next(IntPtr p){
   int code=sqlite3_step(p);
   if(code==100)return true;
   if(code!=101)Check(code);
   return false;
  }
  public string Get(IntPtr p,int i){return Marshal.PtrToStringUni(sqlite3_column_text16(p,i));}
  public void Exec(string sql,params string[] args){var p=Command(sql,args);while(Next(p)){}}
  public string Find(string key){
   var p=Command("select v from ref where k=?",key);
   if(!Next(p))throw new Exception("對照表找不到「"+key+"」");
   string result=Get(p,0);sqlite3_reset(p);return result;
  }
  public void Dispose(){
   foreach(var p in commands.Values)sqlite3_finalize(p);
   if(db!=IntPtr.Zero)sqlite3_close(db);
   File.Delete(file);
  }
 }
 public class Spec {
  public string Role,Left,Op,Right,Title,Kind;
  public int A=-1,B=-1;
  public bool Two(){return new[]{"加","減","乘","除"}.Contains(Op);}
  public string Caption(){return String.IsNullOrWhiteSpace(Title)?Left:Title;}
 }
 public new class Layout {
  public int Version=1;
  public Spec[] Fields;
  public string Key,Return;
  public bool Filtered;
 }
 static decimal Money(object v){
  decimal d;
  if(v==null||!decimal.TryParse(Convert.ToString(v,CultureInfo.InvariantCulture),NumberStyles.Number|NumberStyles.AllowExponent,CultureInfo.InvariantCulture,out d))
   throw new Exception("需要數字，收到「"+v+"」");
  return d;
 }
 static string Required(object value,string name){
  string s=Convert.ToString(value,CultureInfo.InvariantCulture);
  if(String.IsNullOrWhiteSpace(s))throw new Exception("「"+name+"」缺值");
  return s;
 }
 static object Calculate(Spec f,List<object> row,Scratch db){
  object v=row[f.A];
  if(f.Role=="必要"||f.Role=="列"||f.Role=="欄"||f.Role=="加總"||f.Role=="平均"||f.Role=="筆數")Required(v,f.Left);
  switch(f.Op){
   case "原值":break;
   case "加":case "減":case "乘":case "除":
    decimal x=Money(v),y=f.B<0?Money(f.Right):Money(row[f.B]);
    v=f.Op=="加"?x+y:f.Op=="減"?x-y:f.Op=="乘"?x*y:x/y;break;
   case "取前幾字":
    string s=Required(v,f.Left);int len=int.Parse(f.Right);
    v=s.Substring(0,Math.Min(s.Length,len));break;
   case "包含則分類":
    string[] parts=f.Right.Split('|');
    v=Required(v,f.Left).IndexOf(parts[0],StringComparison.OrdinalIgnoreCase)>=0?parts[1]:parts[2];break;
   case "對照查找":v=db.Find(Required(v,f.Left));break;
   case "四捨五入":v=decimal.Round(Money(v),int.Parse(f.Right),MidpointRounding.AwayFromZero);break;
   default:throw new Exception("未知運算 "+f.Op);
  }
  if(f.Kind=="數字")v=Money(v);
  else if(f.Kind=="文字")v=Convert.ToString(v,CultureInfo.InvariantCulture);
  else if(f.Kind!="自動")throw new Exception("未知型態");
  if(f.Role=="加總"||f.Role=="平均")v=Money(v);
  if(f.Role!="明細"&&f.Role!="中間")Required(v,f.Caption());
  return v;
 }
 static void Validate(Layout plan,string[] headers){
  if(plan==null||plan.Version!=1||plan.Fields==null)throw new Exception("範本版本錯誤");
  var names=headers.ToList();var missing=new HashSet<string>();var output=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
  var fs=plan.Fields;
  foreach(var f in fs){
   f.A=names.IndexOf(f.Left);f.B=-1;
   if(f.A<0)missing.Add(String.IsNullOrWhiteSpace(f.Left)?"未指定來源":f.Left);
   if(f.Two()){
    f.B=names.IndexOf(f.Right);decimal number;
    if(f.B<0&&!decimal.TryParse(f.Right,NumberStyles.Number,CultureInfo.InvariantCulture,out number))missing.Add(String.IsNullOrEmpty(f.Right)?"未指定第二欄":f.Right);
   }
   if(f.Op=="包含則分類"&&(f.Right.Split('|').Length!=3||f.Right.Split('|').Any(String.IsNullOrWhiteSpace)))throw new Exception("分類參數請填 關鍵字|符合值|其他值");
   if(f.Op=="四捨五入"||f.Op=="取前幾字"){
    int n;if(!int.TryParse(f.Right,out n)||n<0||(f.Op=="四捨五入"?n>28:n==0))throw new Exception("請確認位數參數");
   }
   if(f.Op=="對照查找"&&(String.IsNullOrWhiteSpace(plan.Key)||String.IsNullOrWhiteSpace(plan.Return)))throw new Exception("請指定對照表的鍵值欄與回傳欄");
   if(f.Role!="必要"&&!output.Add(f.Caption()))throw new Exception("請指定不同的輸出欄名「"+f.Caption()+"」");
   if(f.Role=="中間"&&names.Contains(f.Caption()))throw new Exception("中間欄請使用新的欄名");
   names.Add(f.Caption());
  }
  if(missing.Count>0)throw new Exception("缺少欄位或參數："+String.Join("、",missing));
  int metrics=fs.Count(f=>new[]{"加總","平均","筆數"}.Contains(f.Role));
  if(fs.Any(f=>f.Role=="明細")){
   if(fs.Any(f=>!new[]{"明細","必要","中間"}.Contains(f.Role)))throw new Exception("明細與彙總請分成兩份範本");
  }else if(metrics!=1||fs.Count(f=>f.Role=="欄")>1)throw new Exception("彙總請選一個加總、平均或筆數，最多一個欄維度");
 }
 static void ImportLookup(Scratch db,string path,Layout plan){
  if(String.IsNullOrEmpty(path))throw new Exception("請選擇對照檔");
  string sheetName;
  using(var z=ZipFile.OpenRead(path))sheetName=Sheets(z).Keys.First();
  int key=-1,value=-1,n=0;
  foreach(var r in Excel(path,sheetName,1)){
   if(++n==1){
    string[] h=Names(r);key=Array.IndexOf(h,plan.Key);value=Array.IndexOf(h,plan.Return);
    if(key<0||value<0)throw new Exception("對照檔第一張工作表缺少鍵值欄或回傳欄");
    continue;
   }
   string k=Required(r.ElementAtOrDefault(key),plan.Key);
   db.Exec("insert or ignore into ref values(?,?)",k,Required(r.ElementAtOrDefault(value),plan.Return));
   var q=db.Command("select changes()");db.Next(q);
   if(db.Get(q,0)=="0")throw new Exception("對照表鍵值重複「"+k+"」");
  }
  if(n<2)throw new Exception("對照表沒有資料");
 }
 static IEnumerable<object[]> Report(Layout plan,IEnumerable<object[]> input,string lookup,Action<long> progress){
  using(var it=input.GetEnumerator()){
   if(!it.MoveNext())throw new Exception("尚無來源");
   Validate(plan,it.Current.Cast<string>().ToArray());
   var fs=plan.Fields;
   using(var db=new Scratch()){
    if(fs.Any(f=>f.Op=="對照查找"))ImportLookup(db,lookup,plan);
    bool detailMode=fs.Any(f=>f.Role=="明細");
    int width=it.Current.Length;
    var dims=Enumerable.Range(0,fs.Length).Where(i=>fs[i].Role==(detailMode?"明細":"列")).ToArray();
    var head=dims.Select(i=>fs[i].Caption()).ToList();
    int axis=Array.FindIndex(fs,f=>f.Role=="欄"),metric=Array.FindIndex(fs,f=>new[]{"加總","平均","筆數"}.Contains(f.Role));
    if(detailMode)yield return head.ToArray();
    int n=0;
    var columns=new SortedSet<string>(StringComparer.Ordinal);
    while(it.MoveNext()){
     var row=new List<object>(it.Current);
     if(++n%5000==0)progress(n);
     foreach(var f in fs){
      try{row.Add(Calculate(f,row,db));}
      catch(Exception e){throw new Exception("輸入第 "+n+" 筆，"+f.Caption()+"："+e.Message);}
     }
     var result=dims.Select(i=>row[width+i]).ToArray();
     if(detailMode){yield return result;continue;}
     string col=axis<0?fs[metric].Caption():Required(row[width+axis],"欄");
     columns.Add(col);
     if(columns.Count>1024)throw new Exception("展開超過 1,024 欄，請縮小欄維度");
     db.Exec("insert into facts values(?,?,?)",json.Serialize(result),col,fs[metric].Role=="筆數"?"1":Convert.ToString(row[width+metric],CultureInfo.InvariantCulture));
    }
    if(n==0)throw new Exception("沒有可產出的資料");
    if(detailMode)yield break;
    db.Exec("commit");
    int offset=head.Count;
    var positions=columns.Select((s,i)=>new{s,i}).ToDictionary(x=>x.s,x=>offset+x.i);
    head.AddRange(columns);
    if(head.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=head.Count)throw new Exception("展開後欄名重複，請更改列標題");
    yield return head.ToArray();
    var query=db.Command("select k,c,v from facts order by k,c");
    string last=null;object[] record=null;int[] counts=null;
    bool average=fs[metric].Role=="平均";
    while(db.Next(query)){
     string key=db.Get(query,0);
     if(last!=key){
      if(last!=null)yield return Finish(record,counts,offset,average);
      last=key;record=new object[head.Count];counts=new int[head.Count];
      json.Deserialize<object[]>(key).CopyTo(record,0);
     }
     int j=positions[db.Get(query,1)];
     record[j]=(decimal)(record[j]??0m)+Money(db.Get(query,2));counts[j]++;
    }
    if(last!=null)yield return Finish(record,counts,offset,average);
   }
  }
 }
 static object[] Finish(object[] r,int[] counts,int start,bool average){
  if(average)for(int j=start;j<r.Length;j++)if(counts[j]>0)r[j]=(decimal)r[j]/counts[j];
  return r;
 }
 void Design(){
  var headers=grid.Columns.Cast<DataGridViewColumn>().Select(c=>c.HeaderText).ToArray();
  using(var dialog=new Form{Text="報表中心   /   設計與預覽",Font=Font,Size=new Size(1130,730),MinimumSize=new Size(970,600),StartPosition=FormStartPosition.CenterParent,BackColor=BackColor}){
   var bar=new FlowLayoutPanel{Dock=DockStyle.Top,Height=43};
   var bottom=new FlowLayoutPanel{Dock=DockStyle.Bottom,Height=46};
   var refBar=new FlowLayoutPanel{Dock=DockStyle.Bottom,Height=42};
   var info=new Label{Dock=DockStyle.Bottom,Height=48,ForeColor=Color.Teal,Padding=new Padding(8),Text="可先手填尚未建立的來源欄名，按「另存範本」保留草稿。選取設定列後可移動或刪除。"};
   var preview=new DataGridView{Dock=DockStyle.Bottom,Height=170,ReadOnly=true,AllowUserToAddRows=false,BackgroundColor=Color.White};
   var table=new DataGridView{Dock=DockStyle.Fill,AllowUserToAddRows=false,MultiSelect=false,BackgroundColor=Color.White,AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,EditMode=DataGridViewEditMode.EditOnEnter};
   var note=new Label{Dock=DockStyle.Top,Height=65,Padding=new Padding(8,4,0,0),Text="明細表用「明細」。彙總表可選多個「列」、一個「欄」及一個加總、平均或筆數。「必要」只檢查，「中間」可供後續列引用。\n四則運算填第二欄名或常數。分類填「關鍵字|符合值|其他值」。對照查找使用另一份 XLSX 的首張表、首列標題。\n輸出欄名留空時沿用來源欄名。預覽與匯出會逐筆檢查，預覽只顯示前 100 筆。"};
   dialog.Controls.Add(table);dialog.Controls.Add(preview);dialog.Controls.Add(info);dialog.Controls.Add(refBar);dialog.Controls.Add(bottom);dialog.Controls.Add(note);dialog.Controls.Add(bar);
   Action<string,string[]> choice=(title,values)=>{
    var col=new DataGridViewComboBoxColumn{HeaderText=title,FlatStyle=FlatStyle.Flat};col.Items.AddRange(values);table.Columns.Add(col);
   };
   choice("用途",new[]{"明細","列","欄","加總","平均","筆數","必要","中間"});
   table.Columns.Add("src","來源欄名");
   choice("運算",new[]{"原值","加","減","乘","除","取前幾字","四捨五入","包含則分類","對照查找"});
   table.Columns.Add("arg","第二欄或參數");table.Columns.Add("title","輸出欄名");
   choice("型態",new[]{"自動","文字","數字"});
   foreach(DataGridViewColumn col in table.Columns)col.SortMode=DataGridViewColumnSortMode.NotSortable;
   var source=new ComboBox{Width=180};source.Items.AddRange(headers);
   if(headers.Length>0)source.SelectedIndex=0;
   var key=new TextBox{Width=135};var ret=new TextBox{Width=135};
   var filtered=new CheckBox{Text="只用主畫面符合列（"+hits.ToString("N0")+" 筆）",AutoSize=true,Padding=new Padding(0,6,0,0)};
   string lookup=null;
   var refName=new Label{Width=260,AutoEllipsis=true,Text="未選擇對照檔"};
   Action<FlowLayoutPanel,string,Action> add=(p,title,act)=>{
    var btn=new Button{AutoSize=true,Text=title,BackColor=Color.Teal,ForeColor=Color.White,FlatStyle=FlatStyle.Flat};
    btn.Click+=(s,e)=>{try{table.EndEdit();act();}catch(Exception ex){info.Text=ex.Message;MessageBox.Show(dialog,ex.Message,"請確認報表設定");}};
    p.Controls.Add(btn);
   };
   Action<Spec> put=f=>table.Rows.Add(f.Role,f.Left,f.Op,f.Right,f.Title,f.Kind);
   Func<Layout> read=()=>new Layout{Key=key.Text.Trim(),Return=ret.Text.Trim(),Filtered=filtered.Checked,Fields=table.Rows.Cast<DataGridViewRow>().Select(r=>{
    string[] x=r.Cells.Cast<DataGridViewCell>().Select(c=>Convert.ToString(c.Value).Trim()).ToArray();
    return new Spec{Role=x[0],Left=x[1],Op=x[2],Right=x[3],Title=x[4],Kind=x[5]};
   }).ToArray()};
   Action invalidate=()=>{if(preview.ColumnCount>0){preview.Columns.Clear();info.Text="設定已變動，請重新預覽。";}};
   table.CellValueChanged+=(s,e)=>invalidate();table.RowsRemoved+=(s,e)=>invalidate();table.RowsAdded+=(s,e)=>invalidate();
   key.TextChanged+=(s,e)=>invalidate();ret.TextChanged+=(s,e)=>invalidate();filtered.CheckedChanged+=(s,e)=>invalidate();
   bar.Controls.Add(source);
   add(bar,"新增欄位",()=>put(new Spec{Role="明細",Left=source.Text,Op="原值",Kind="自動"}));
   add(bar,"刪除",()=>{if(table.CurrentRow!=null)table.Rows.RemoveAt(table.CurrentRow.Index);});
   Action<int> move=step=>{
    if(table.CurrentRow==null)return;
    int i=table.CurrentRow.Index,j=i+step;if(j<0||j>=table.RowCount)return;
    var r=table.Rows[i];table.Rows.RemoveAt(i);table.Rows.Insert(j,r);table.CurrentCell=table[1,j];
   };
   add(bar,"上移",()=>move(-1));add(bar,"下移",()=>move(1));
   add(bar,"檢查欄位",()=>{Validate(read(),headers);info.Text="來源欄名已對應。按預覽檢查內容及對照檔。";});
   add(bar,"另存範本",()=>{
    using(var d=new SaveFileDialog{Filter="報表設定|*.report.json",FileName="報表草稿.report.json"}){
     if(d.ShowDialog(dialog)!=DialogResult.OK)return;
     Atomic(d.FileName,json.Serialize(read()));info.Text="已儲存設定，不含原始資料與對照檔。";
    }
   });
   add(bar,"開啟範本",()=>{
    using(var d=new OpenFileDialog{Filter="報表設定|*.json"}){
     if(d.ShowDialog(dialog)!=DialogResult.OK)return;
     var plan=json.Deserialize<Layout>(File.ReadAllText(d.FileName));
     if(plan==null||plan.Version!=1||plan.Fields==null||plan.Fields.Any(f=>f==null||!((DataGridViewComboBoxColumn)table.Columns[0]).Items.Contains(f.Role)||!((DataGridViewComboBoxColumn)table.Columns[2]).Items.Contains(f.Op)||!((DataGridViewComboBoxColumn)table.Columns[5]).Items.Contains(f.Kind)))throw new Exception("不支援的報表範本");
     table.Rows.Clear();foreach(var f in plan.Fields)put(f);
     key.Text=plan.Key;ret.Text=plan.Return;filtered.Checked=plan.Filtered;lookup=null;refName.Text="未選擇對照檔";info.Text="已開啟 "+d.SafeFileName+"，請確認篩選範圍和對照檔。";
    }
   });
   add(refBar,"選對照檔",()=>{
    using(var d=new OpenFileDialog{Filter="Excel|*.xlsx"})if(d.ShowDialog(dialog)==DialogResult.OK){lookup=d.FileName;refName.Text=d.SafeFileName;invalidate();}
   });
   refBar.Controls.Add(refName);refBar.Controls.Add(new Label{Text="鍵值欄",AutoSize=true});refBar.Controls.Add(key);refBar.Controls.Add(new Label{Text="回傳欄",AutoSize=true});refBar.Controls.Add(ret);
   bool working=false;
   dialog.FormClosing+=(s,e)=>e.Cancel=working;
   Action<string> execute=async mode=>{
    string temp=null;
    try{
     Require();var plan=read();Validate(plan,headers);
     string dest=null;
     if(mode!="預覽"){
      using(var d=new SaveFileDialog{Filter=mode=="XLSX"?"Excel|*.xlsx":"報表資料|*.jsonl",FileName="報表結果"}){
       if(d.ShowDialog(dialog)!=DialogResult.OK)return;
       dest=d.FileName;
       if(new[]{original,input,lookup}.Contains(dest,StringComparer.OrdinalIgnoreCase))throw new Exception("請另存新檔");
       temp=dest+"."+Guid.NewGuid()+".tmp";
      }
     }
     working=true;bar.Enabled=bottom.Enabled=refBar.Enabled=table.Enabled=false;preview.Columns.Clear();
     info.Text="逐筆檢查中…";
     var sample=new List<object[]>();long count=-1;
     await System.Threading.Tasks.Task.Run(()=>{
      var result=Report(plan,Rows(current,edits).Where((r,i)=>!plan.Filtered||VisibleRow(i)),lookup,n=>dialog.BeginInvoke(new Action(()=>info.Text="已檢查 "+n.ToString("N0")+" 筆")));
      if(mode=="預覽"){foreach(var row in result)if(++count<=100)sample.Add(row);}
      else if(mode=="XLSX")Export(temp,result,n=>{});
      else Save(temp,result,n=>{});
      if(dest!=null){if(File.Exists(dest))File.Replace(temp,dest,null);else File.Move(temp,dest);}
     });
     if(dest==null){
      foreach(string title in sample[0])preview.Columns.Add("r"+preview.ColumnCount,title);
      foreach(var row in sample.Skip(1))preview.Rows.Add(row);
      info.Text="已檢查全部輸入，報表共 "+count.ToString("N0")+" 筆，預覽前 100 筆。";
     }else info.Text="已輸出 "+dest;
    }catch(Exception ex){if(testing)throw;info.Text=ex.Message;MessageBox.Show(dialog,ex.Message,"無法產出報表");}
    finally{working=false;bar.Enabled=bottom.Enabled=refBar.Enabled=table.Enabled=true;if(temp!=null&&File.Exists(temp))try{File.Delete(temp);}catch(IOException){}}
   };
   bottom.Controls.Add(filtered);
   foreach(string mode in new[]{"預覽","XLSX","JSONL"})add(bottom,mode=="預覽"?mode:"匯出 "+mode,()=>execute(mode));
   if(testing){
    dialog.ShowInTaskbar=false;dialog.StartPosition=FormStartPosition.Manual;dialog.Location=new Point(-30000,-30000);
    dialog.Show();
    put(new Spec{Role="加總",Left="借方",Right="貸方",Op="減",Kind="數字",Title="淨額"});
    table.EndEdit();
    execute("預覽");
    while(working){Application.DoEvents();System.Threading.Thread.Sleep(10);}
    if(preview.RowCount!=1||Convert.ToDecimal(preview[0,0].Value)!=70.25m*total)throw new Exception("preview mismatch");
    dialog.Hide();
   }else dialog.ShowDialog(this);
  }
 }
 static void ReportTest(int n){
  var layout=new Layout{Fields=new[]{
   new Spec{Role="列",Op="取前幾字",Kind="文字",Left="摘要",Right="1",Title="組別"},
   new Spec{Role="欄",Op="原值",Kind="文字",Left="年度"},
   new Spec{Role="加總",Op="減",Kind="數字",Left="借方",Right="貸方",Title="淨額"}}};
  var input=new[]{new object[]{"摘要","年度","借方","貸方"},new object[]{"租金","110",100.25m,30},new object[]{"租屋","110",20,10},new object[]{"薪資","111",3,3}};
  Action<long> log=i=>{};
  var result=Report(json.Deserialize<Layout>(json.Serialize(layout)),input,null,log).ToArray();
  var rent=result.Single(r=>r[0].ToString()=="租");var salary=result.Single(r=>r[0].ToString()=="薪");
  if((decimal)rent[1]!=80.25m||rent[2]!=null||salary[1]!=null||(decimal)salary[2]!=0m)throw new Exception("pivot");
  var file=NewFile();Export(file,result,log);
  if(Excel(file,"資料1",1).Count()!=3)throw new Exception("export");
  layout.Fields[1].Left="案場";
  try{Report(layout,input,null,log).ToArray();throw new Exception("missing");}catch(Exception ex){if(!ex.Message.Contains("案場"))throw;}
  var refFile=NewFile();
  var refRows=new[]{new object[]{"代碼","名稱"},new object[]{"租金","A"},new object[]{"租屋","B"},new object[]{"薪資","C"}};
  Export(refFile,refRows,log);
  layout.Key="代碼";layout.Return="名稱";
  layout.Fields=new[]{new Spec{Role="明細",Left="摘要",Kind="文字",Op="對照查找",Title="案場"}};
  if((string)Report(layout,input,refFile,log).Last()[0]!="C")throw new Exception("lookup");
  string dup=NewFile();Export(dup,refRows.Concat(refRows.Skip(1)),log);
  try{Report(layout,input,dup,log).ToArray();throw new Exception("duplicate");}catch(Exception ex){if(!ex.Message.Contains("重複"))throw;}
  layout.Fields=new[]{new Spec{Role="加總",Left="借方",Right="貸方",Kind="數字",Op="減"}};
  if((decimal)Report(layout,Sample(n),null,log).Last()[0]!=70.25m*n)throw new Exception("total");
  layout.Fields[0].Op="除";layout.Fields[0].Right="0";
  try{Report(layout,input,null,log).ToArray();throw new Exception("zero denominator");}catch(Exception ex){if(!ex.Message.Contains("第 1 筆"))throw;}
  layout.Fields=new[]{new Spec{Role="中間",Left="借方",Right="貸方",Title="淨額",Kind="數字",Op="減"},new Spec{Role="平均",Left="淨額",Kind="數字",Op="原值",Title="平均淨額"}};
  if((decimal)Report(layout,input,null,log).Last()[0]!=80.25m/3)throw new Exception("calculated average");
  var backup=NewFile();Save(backup,Report(layout,input,null,log),log);
  if(Convert.ToDecimal(Read(backup).Last()[0])!=26.75m)throw new Exception("json");
  Console.WriteLine("PASS pivot null zero lookup duplicates template xlsx total "+n+" peak MB "+System.Diagnostics.Process.GetCurrentProcess().PeakWorkingSet64/1048576);
 }
}
