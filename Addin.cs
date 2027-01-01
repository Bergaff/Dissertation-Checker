using System;
using System.IO;
using System.Text;
using System.Collections.Generic;
using System.Linq;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Reflection;
using System.Drawing;
using System.Windows.Forms;
using System.ComponentModel;
using System.Text.RegularExpressions;

[assembly: ComVisible(false)]
[assembly: AssemblyVersion("1.9.2.0")]
namespace DissertationAuditor {
 [ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
 public interface IDTExtensibility2 {
  [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object app,int mode,[MarshalAs(UnmanagedType.IDispatch)] object addin,[In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
  [DispId(2)] void OnDisconnection(int mode,[In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
  [DispId(3)] void OnAddInsUpdate([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
  [DispId(4)] void OnStartupComplete([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
  [DispId(5)] void OnBeginShutdown([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
 }
 [ComVisible(true),Guid("000C0396-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
 public interface IRibbonExtensibility {
  [DispId(1)] string GetCustomUI(string ribbonID);
 }
 [ComVisible(true),Guid("AD0981EB-E7E5-4A89-B236-8153E1F49CF7"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
 public interface ICommands {
  [DispId(101)] void Audit([MarshalAs(UnmanagedType.IDispatch)] object button);
  [DispId(102)] void Results([MarshalAs(UnmanagedType.IDispatch)] object button);
  [DispId(106)] void ImportTex([MarshalAs(UnmanagedType.IDispatch)] object button);
  [DispId(105)] void Literature([MarshalAs(UnmanagedType.IDispatch)] object button);
  [DispId(104)] void Requirements([MarshalAs(UnmanagedType.IDispatch)] object button);
  [DispId(103)] void Full([MarshalAs(UnmanagedType.IDispatch)] object button);
 }
 [ComVisible(true),Guid("847F3312-79C9-49F2-94F3-0DFD4749F43B"),ProgId("DissertationAuditor.Word"),ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(ICommands))]
 public class Connect:ICommands,IDTExtensibility2,IRibbonExtensibility {
  object application;
  AuditWindow form;
  internal static string Root=Path.GetDirectoryName(typeof(Connect).Assembly.Location);
  internal static ProcessStartInfo Python(string script){
   string python=File.ReadAllText(Path.Combine(Root,"python.txt"),Encoding.UTF8).Trim();
   if(!File.Exists(python))throw new Exception("Python не найден. Повторите установку.");
   return new ProcessStartInfo(python,"-E -s -B \""+Path.Combine(Root,script)+"\""){
    WorkingDirectory=Root,UseShellExecute=false,CreateNoWindow=true};
  }
  public string GetCustomUI(string ribbonID){
   return @"<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui'><ribbon><tabs>
   <tab id='daTab' label='Аудитор'><group id='daCheck' label='Dissertation Auditor 1.9.2'>
   <button id='daRun' label='Проверить DOCX' size='large' imageMso='SpellingAndGrammar' onAction='Audit'/>
   <button id='daShow' label='Замечания' onAction='Results'/>
   <button id='daLit' label='Литература' onAction='Literature'/>
   <button id='daProfile' label='Требования…' onAction='Requirements'/>
   <button id='daApp' label='Полная программа' onAction='Full'/>
   </group>
   <group id='daImport' label='Импорт'>
   <button id='daTex' label='LaTeX → Word' size='large' imageMso='FileOpen' onAction='ImportTex'
    screentip='Импортировать проект LaTeX' supertip='Выберите главный файл .tex, чтобы создать новый документ Word с помощью Pandoc.'/>
   </group></tab></tabs></ribbon></customUI>";
  }
  public void OnConnection(object app,int mode,object addin,ref Array custom){application=app;}
  public void OnDisconnection(int mode,ref Array custom){Stop();application=null;}
  public void OnAddInsUpdate(ref Array custom){}
  public void OnStartupComplete(ref Array custom){}
  public void OnBeginShutdown(ref Array custom){Stop();}
  void Stop(){if(form!=null && !form.IsDisposed) form.Close();form=null;}
  public void Audit(object button){Open(true);}
  public void Results(object button){Open(false);}
  public void Literature(object button){
   try{
    dynamic word=application;
    string path="";
    if(word.Documents.Count>0){
     dynamic doc=word.ActiveDocument;
     if(!doc.Saved)throw new Exception("Сначала сохраните изменения в Word.");
     path=doc.FullName;
     AuditWindow.ValidateFile(path);
    }
    var start=Python("mendeley.py");
    start.Arguments+=" --stdin";start.RedirectStandardInput=true;
    using(var process=Process.Start(start)){
     process.StandardInput.WriteLine(Convert.ToBase64String(Encoding.UTF8.GetBytes(path)));
     process.StandardInput.Close();
    }
   }catch(Exception e){MessageBox.Show(e.Message,"Литература");}
  }
  public void ImportTex(object button){OpenTexImporter();}
  internal static void OpenTexImporter(){
   try{
    using(var process=Process.Start(Python("latex_import.py"))){}
   }catch(Exception e){MessageBox.Show(e.Message,"LaTeX → Word");}
  }
  public void Requirements(object button){try{Process.Start(Python("profiles.py"));}catch(Exception e){MessageBox.Show(e.Message);}}
  public void Full(object button){try{Process.Start(Python("auditor.py"));}catch(Exception e){MessageBox.Show(e.Message);}}
  void Open(bool run){
   try{
    if(form==null||form.IsDisposed){
     form=new AuditWindow(application);
     IntPtr hwnd=GetActiveWindow();
     if(hwnd==IntPtr.Zero) form.Show(); else form.Show(new Owner(hwnd));
    }
    form.Activate(); if(run)form.Run();
   }catch(Exception e){MessageBox.Show(e.Message,"Аудитор");}
  }
  [DllImport("user32.dll")] static extern IntPtr GetActiveWindow();
  class Owner:IWin32Window{
   public IntPtr Handle{get;private set;}
   public Owner(IntPtr handle){Handle=handle;}
  }
 }
 internal class Issue {
  public string[] Fields;
  public bool Hidden;
  public string Token,Anchor;
  public long Batch;
  public Issue(string[] f){
   Fields=f.Take(4).ToArray();Token=f[4];Anchor=f[6];Batch=long.Parse(f[5]);Hidden=Batch>0;
  }
 }
 internal class AuditWindow:Form {
  dynamic app;
  string source="",stamp="",abstractPath="",abstractStamp="";
  List<Issue> rows=new List<Issue>();
  Stack<List<Issue>> history=new Stack<List<Issue>>();
  ListView list=new ListView();
  ComboBox categories=new ComboBox();
  TextBox query=new TextBox(),detail=new TextBox();
  Label status=new Label();
  Button run,compare,toggleHidden;
  bool viewingHidden=false;
  string storageWarning="";
  int storedCount;
  bool running=false,changing=false;
  int column=-1;bool reverse;
  Button ActionButton(FlowLayoutPanel bar,string label,Action action){
   Button b=new Button{Text=label,AutoSize=true,FlatStyle=FlatStyle.System};
   b.Click+=(o,e)=>action();bar.Controls.Add(b);return b;
  }
  internal AuditWindow(object application){
   app=application;Text="Аудитор  •  Word 1.9.2";Font=new Font("Segoe UI",9);
   Size=new Size(780,620);MinimumSize=new Size(570,420);ShowInTaskbar=false;
   StartPosition=FormStartPosition.CenterScreen;
   TableLayoutPanel layout=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=6,Padding=new Padding(8)};
   layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
   for(int i=0;i<6;i++)layout.RowStyles.Add(i==3?new RowStyle(SizeType.Percent,100):new RowStyle(SizeType.AutoSize));
   Controls.Add(layout);
   FlowLayoutPanel bar=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true};
   layout.Controls.Add(bar,0,0);
   run=ActionButton(bar,"Проверить активный DOCX",Run);
   compare=ActionButton(bar,"С авторефератом…",Compare);
   ActionButton(bar,"Перейти  ↵",Jump);
   var importTex=ActionButton(bar,"LaTeX → Word",Connect.OpenTexImporter);
   importTex.Name="daImportTex";
   importTex.AccessibleDescription="Создать новый DOCX из проекта LaTeX";
   status.Text="Откройте сохранённую диссертацию в Word.";status.AutoSize=true;
   status.ForeColor=Color.Teal;status.Margin=new Padding(5,6,5,6);layout.Controls.Add(status,0,1);
   FlowLayoutPanel filters=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true};
   layout.Controls.Add(filters,0,2);
   categories.DropDownStyle=ComboBoxStyle.DropDownList;categories.Width=220;
   categories.Items.Add("Все причины");categories.SelectedIndex=0;
   filters.Controls.Add(categories);
   filters.Controls.Add(new Label{Text="Поиск",AutoSize=true,Margin=new Padding(5,7,0,0)});
   query.Width=180;filters.Controls.Add(query);
   ActionButton(filters,"Сбросить",()=>{column=-1;query.Clear();categories.SelectedIndex=0;Render();});
   toggleHidden=ActionButton(filters,"Скрытые",()=>{viewingHidden=!viewingHidden;Render();});
   categories.SelectedIndexChanged+=(o,e)=>Render();query.TextChanged+=(o,e)=>Render();
   list.View=View.Details;list.FullRowSelect=true;list.MultiSelect=true;
   list.Dock=DockStyle.Fill;list.HideSelection=false;list.GridLines=true;
   list.Columns.Add("Категория ▾",152);list.Columns.Add("Место",115);list.Columns.Add("Что проверить",280);list.Columns.Add("Начало абзаца",315);
   layout.Controls.Add(list,0,3);
   list.ColumnClick+=(o,e)=>{if(e.Column==0){categories.DroppedDown=true;return;}reverse=column==e.Column&&!reverse;column=e.Column;Render();};
   list.SelectedIndexChanged+=(o,e)=>{
    if(changing)return;
    if(list.SelectedItems.Count==1)detail.Text=String.Join(Environment.NewLine,((Issue)list.SelectedItems[0].Tag).Fields);
    else detail.Text="Выделено строк — "+list.SelectedItems.Count;};
   list.MouseClick+=(o,e)=>{
    if(e.Button!=MouseButtons.Left || Control.ModifierKeys!=Keys.None || changing || running)return;
    var hit=list.GetItemAt(e.X,e.Y);
    if(hit==null || !hit.Selected || list.SelectedItems.Count!=1)return;
    var row=(Issue)hit.Tag;
    if(!Regex.IsMatch(row.Fields[1],@"^(Абзац|Автореферат|Раздел) \d+$")){
     detail.Text="Общее замечание без адреса в Word."+Environment.NewLine+String.Join(Environment.NewLine,row.Fields);return;
    }
    jumpTimer.Stop();pendingJump=row;
    if(row==lastJump && sinceJump.IsRunning && sinceJump.ElapsedMilliseconds<SystemInformation.DoubleClickTime)return;
    jumpTimer.Start();
   };
   Disposed+=(o,e)=>jumpTimer.Dispose();
   jumpTimer.Tick+=(o,e)=>{
    jumpTimer.Stop();
    if(running || changing || navigating || list.SelectedItems.Count!=1 || list.SelectedItems[0].Tag!=pendingJump)return;
    lastJump=pendingJump;pendingJump=null;
    Navigate(true);
    sinceJump.Restart();
   };
   list.KeyDown+=(o,e)=>{
    if(e.KeyCode==Keys.Delete)HideRows();
    else if(e.Control&&e.KeyCode==Keys.Z)UndoRows();
    else if(e.Control&&e.KeyCode==Keys.A){foreach(ListViewItem item in list.Items)item.Selected=true;}
    else if(e.KeyCode==Keys.Enter)Jump();
    else return;e.SuppressKeyPress=true;
   };
   detail.Multiline=true;detail.ReadOnly=true;detail.ScrollBars=ScrollBars.Vertical;detail.Height=95;detail.Dock=DockStyle.Fill;
   layout.Controls.Add(detail,0,4);
   FlowLayoutPanel actions=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true};
   layout.Controls.Add(actions,0,5);
   ActionButton(actions,"Скрыть / вернуть (Del)",HideRows);
   ActionButton(actions,"Перенести скрытия…",ImportHidden);
   ActionButton(actions,"Вернуть все",ResetHidden);ActionButton(actions,"Вернуть (Ctrl+Z)",UndoRows);
   ActionButton(actions,"Копировать начало",()=>{
    if(list.SelectedItems.Count==1){
     string t=((Issue)list.SelectedItems[0].Tag).Fields[3].TrimEnd('…');
     if(t.Length>0)try{Clipboard.SetText(t);}catch(Exception ex){Warn(ex.Message);}
    }});
  }
  void Warn(string message){MessageBox.Show(this,message,"Аудитор");}
  void ImportHidden(){
   if(running || source==""){Warn("Сначала проверьте документ.");return;}
   using(var dlg=new OpenFileDialog{Title="Выберите прежнюю версию DOCX с сохранёнными скрытиями",Filter="Word (*.docx)|*.docx",CheckFileExists=false}){
    if(dlg.ShowDialog(this)!=DialogResult.OK)return;
    var keys=new HashSet<string>();
    if(!Persist("import",rows.Where(r=>!r.Hidden),dlg.FileName,keys))return;
    var group=rows.Where(r=>!r.Hidden && keys.Contains(r.Token)).ToList();
    if(group.Count==0){Warn("Для выбранного пути нет совпадающих открытых замечаний.");return;}
    if(MessageBox.Show(this,"Скрыть совпадающие замечания в текущем документе ("+group.Count+")?","Аудитор",MessageBoxButtons.YesNo)!=DialogResult.Yes)return;
    if(!Persist("hide",group))return;
    foreach(var row in group)row.Hidden=true;
    history.Push(group);Render();
   }
  }
  bool Persist(string action,IEnumerable<Issue> group,string previous=null,HashSet<string> matches=null){
   if(running || source=="")return false;
   try{
    var start=Connect.Python("hidden.py");
    start.Arguments+=" "+action;
    start.RedirectStandardInput=true;start.RedirectStandardOutput=true;
    using(var process=Process.Start(start)){
     process.StandardInput.WriteLine(Convert.ToBase64String(Encoding.UTF8.GetBytes(source)));
     if(previous!=null)process.StandardInput.WriteLine(Convert.ToBase64String(Encoding.UTF8.GetBytes(previous)));
     foreach(var row in group)process.StandardInput.WriteLine(row.Token);
     process.StandardInput.Close();
     string result=process.StandardOutput.ReadToEnd().Trim();
     process.WaitForExit();
     if(matches!=null){
      var lines=result.Split(new char[]{'\r','\n'},StringSplitOptions.RemoveEmptyEntries);
      foreach(string key in lines.Take(lines.Length-1))matches.Add(key);
      result=lines.LastOrDefault();
     }
     if(process.ExitCode!=0 || result!="OK")throw new IOException("Проверьте доступ к локальному хранилищу.");
    }
    if(action=="clear")storedCount=0;
    else if(action=="hide")storedCount+=group.Count();
    else if(action=="restore")storedCount=Math.Max(0,storedCount-group.Count());
    return true;
   }catch(Exception e){Warn("Изменения скрытых замечаний не сохранены. "+e.Message);return false;}
  }
  void ResetHidden(){
   if(running || source=="")return;
   if(MessageBox.Show(this,"Вернуть все скрытые замечания для "+Path.GetFileName(source)+" на всех проверках и профилях?","Аудитор",MessageBoxButtons.YesNo)!=DialogResult.Yes)return;
   if(!Persist("clear",Enumerable.Empty<Issue>()))return;
   foreach(var row in rows)row.Hidden=false;
   history.Clear();viewingHidden=false;Render();
  }
  void HideRows(){
   var group=list.SelectedItems.Cast<ListViewItem>().Select(x=>(Issue)x.Tag).ToList();
   if(group.Count==0 || !Persist(viewingHidden?"restore":"hide",group))return;
   foreach(var row in group)row.Hidden=!viewingHidden;
   if(!viewingHidden)history.Push(group);
   else{
    var restored=new HashSet<Issue>(group);
    foreach(var batch in history)batch.RemoveAll(restored.Contains);
   }
   Render();
  }
  void UndoRows(){
   while(history.Count>0 && history.Peek().Count==0)history.Pop();
   if(history.Count==0 || !Persist("restore",history.Peek()))return;
   var group=history.Pop();foreach(var row in group)row.Hidden=false;
   viewingHidden=false;Render();
   var set=new HashSet<Issue>(group);
   foreach(ListViewItem item in list.Items)if(set.Contains((Issue)item.Tag))item.Selected=true;
  }
  static string Fold(string s){return s.ToLowerInvariant().Replace('ё','е');}
  void Render(){
   if(changing||running||source=="")return;
   changing=true;list.BeginUpdate();
   try{
    list.Items.Clear();
    string term=Fold(query.Text.Trim());
    toggleHidden.Text=viewingHidden?"К открытым":"Скрытые";
    var visible=rows.Where(r=>r.Hidden==viewingHidden&&(categories.SelectedIndex<=0||r.Fields[0]==categories.Text)&&r.Fields.Any(f=>Fold(f).Contains(term)));
    if(column>=0){
     Func<Issue,string> key=r=>Regex.Replace(r.Fields[column],@"\d+",m=>m.Value.PadLeft(12,'0'));
     visible=reverse?visible.OrderByDescending(key):visible.OrderBy(key);
    }
    foreach(var r in visible)list.Items.Add(new ListViewItem(r.Fields){Tag=r});
    status.Text=Path.GetFileName(source)+"   •   Показано "+list.Items.Count+" из "+rows.Count+"   •   Скрыто "+rows.Count(r=>r.Hidden)+"   •   На диске "+storedCount+(abstractPath==""?"":"   •   С авторефератом");
    detail.Text=viewingHidden?"Скрытые замечания. Выделите строки и нажмите Delete, чтобы вернуть их.":"Щелчок или Enter — перейти к абзацу. Ctrl и Shift — выделить несколько строк.";
   }finally{list.EndUpdate();changing=false;}
  }
  static string Stamp(string path){
   var info=new FileInfo(path);
   return info.LastWriteTimeUtc.Ticks.ToString()+"/"+info.Length;
  }
  internal static void ValidateFile(string path){
   if(!Regex.IsMatch(path,@"^[a-zA-Z]:\\")||!path.EndsWith(".docx",StringComparison.OrdinalIgnoreCase)
      ||new DriveInfo(Path.GetPathRoot(path)).DriveType==DriveType.Network||!File.Exists(path))
    throw new Exception("Выберите локальный файл .docx на диске компьютера.");
  }
  static string Decode(string text){return Encoding.UTF8.GetString(Convert.FromBase64String(text));}
  string profileName="";
  List<Issue> Scan(string path,string other){
   var start=Connect.Python("word_bridge.py");
   start.Arguments+=" --named --hidden --anchors --neighbors";
   start.RedirectStandardInput=true;start.RedirectStandardOutput=true;
   var result=new List<Issue>();
   using(var process=Process.Start(start)){
    foreach(string file in new[]{path,other})if(file!="")process.StandardInput.WriteLine(Convert.ToBase64String(Encoding.UTF8.GetBytes(file)));
    process.StandardInput.Close();
    string line;
    while((line=process.StandardOutput.ReadLine())!=null){
     if(line.StartsWith("#")){storedCount=int.Parse(line.Substring(1));continue;}
     if(line.StartsWith("~")){storageWarning=Decode(line.Substring(1));continue;}
     if(line.StartsWith("@")){profileName=Decode(line.Substring(1));continue;}
     if(line.StartsWith("!"))throw new Exception(Decode(line.Substring(1)));
     var fields=line.Split('\t').Select(Decode).ToArray();
     if(fields.Length!=7)throw new Exception("Некорректный ответ модуля проверки.");
     result.Add(new Issue(fields));
    }
    process.WaitForExit();
    if(process.ExitCode!=0)throw new Exception("Проверка не завершена. Запустите START.bat для диагностики.");
   }
   return result;
  }
  void Compare(){
   using(var dlg=new OpenFileDialog{Title="Выберите сохранённый автореферат",Filter="Word (*.docx)|*.docx"}){
    if(dlg.ShowDialog(this)==DialogResult.OK)BeginScan(dlg.FileName);
   }
  }
  public void Run(){BeginScan("");}
  void BeginScan(string other){
   if(running)return;
   try{
    if(app.Documents.Count==0)throw new Exception("Откройте диссертацию в Word.");
    dynamic doc=app.ActiveDocument;
    if(!doc.Saved)throw new Exception("Сначала сохраните изменения в Word (Ctrl+S).");
    string path=doc.FullName;ValidateFile(path);
    if(other!=""){
     ValidateFile(other);
     if(String.Equals(path,other,StringComparison.OrdinalIgnoreCase))throw new Exception("Выберите два разных документа.");
    }
    string version=Stamp(path),version2=other==""?"":Stamp(other);
    jumpTimer.Stop();pendingJump=lastJump=null;mainIndex=otherIndex=null;
    storageWarning="";viewingHidden=false;running=true;run.Enabled=compare.Enabled=false;list.Items.Clear();history.Clear();rows.Clear();source="";
    status.Text="Идёт локальная проверка…";detail.Clear();
    var worker=new BackgroundWorker();
    worker.DoWork+=(s,e)=>{e.Result=Scan(path,other);};
    worker.RunWorkerCompleted+=(s,e)=>{
     if(IsDisposed||Disposing)return;
     running=false;run.Enabled=compare.Enabled=true;
     if(e.Error!=null){status.Text="Не удалось проверить документ";Warn(e.Error.Message);return;}
     Text="Аудитор 1.9.2  •  "+profileName;
     rows=(List<Issue>)e.Result;source=path;stamp=version;abstractPath=other;abstractStamp=version2;
     foreach(var batch in rows.Where(r=>r.Hidden).GroupBy(r=>r.Batch).OrderBy(g=>g.Key))history.Push(batch.ToList());
     changing=true;categories.Items.Clear();categories.Items.Add("Все причины");
     foreach(string c in rows.Select(r=>r.Fields[0]).Distinct().OrderBy(x=>x))categories.Items.Add(c);
     categories.SelectedIndex=0;query.Clear();column=-1;changing=false;Render();
     if(storageWarning!="")Warn(storageWarning);
    };
    worker.RunWorkerAsync();
   }catch(Exception e){Warn(e.Message);}
  }
  static string Normalize(string s){
   var result=new StringBuilder(s.Length);
   foreach(char c in s){
    if(Char.IsWhiteSpace(c) || Char.IsControl(c) || c=='\u00ad' || c=='\u200b' || c=='\ufeff' || c=='\ufffc')continue;
    result.Append("‐‑–—−".IndexOf(c)>=0?'-':Char.ToLowerInvariant(c));
   }
   return result.ToString().TrimEnd('…');
  }
  // Word positions can differ from plain-text offsets because of fields and tables.
  // Cache only managed data. Never retain a COM Range across edits or documents.
  internal sealed class StoryIndex {
   readonly string[] lines;
   public readonly string Snapshot;
   public bool FromEdits;
   readonly int[] positions;
   public StoryIndex(string story){
    Snapshot=story;
    lines=story.Split('\r');positions=new int[lines.Length];
    int offset=0;
    for(int i=0;i<lines.Length;i++){
     string raw=lines[i];
     positions[i]=offset;
     offset+=raw.Length+1;
     lines[i]=Normalize(raw);
    }
   }
   public int Locate(string text,int number,bool changed,out bool exact){
    int full=-1,prefix=-1;
    for(int i=0;i<lines.Length;i++){
     if(!lines[i].StartsWith(text,StringComparison.Ordinal))continue;
     if(lines[i]==text)full=full==-1?i:-2;
     prefix=prefix==-1?i:-2;
    }
    exact=full!=-1;
    int index=exact?full:prefix;
    if(index==-2 && !changed && number>0 && number<=lines.Length &&
       (exact?lines[number-1]==text:lines[number-1].StartsWith(text,StringComparison.Ordinal)))
     index=number-1;
    if(index==-2)throw new InvalidOperationException("Несколько совпадений. Используйте «Копировать начало» и Ctrl+F.");
    if(index<0)throw new Exception("Начало абзаца не найдено. Обновите проверку или используйте «Копировать начало» и Ctrl+F.");
    return index;
   }
   public int ByNeighbors(string text,bool exact,string before,string after){
    int best=0,found=-1;
    for(int i=0;i<lines.Length;i++){
     if(exact ? lines[i]!=text : !lines[i].StartsWith(text,StringComparison.Ordinal))continue;
     int prev=i-1,next=i+1,score=0;
     while(prev>=0 && lines[prev].Length==0)prev--;
     while(next<lines.Length && lines[next].Length==0)next++;
     if(prev>=0 && before.Length>0 && lines[prev].StartsWith(before,StringComparison.Ordinal))score++;
     if(next<lines.Length && after.Length>0 && lines[next].StartsWith(after,StringComparison.Ordinal))score++;
     if(score>best){best=score;found=i;}
     else if(score==best)found=-1;
    }
    return found;
   }
   public int Position(int index){
    int start=positions[index];
    while(start<Snapshot.Length && Snapshot[start]=='\a')start++;
    return start;
   }
   public int UniquePart(string part){
    int found=-1;
    for(int i=0;i<lines.Length;i++){
     if(!lines[i].Contains(part))continue;
     if(found>=0)return -1;
     found=i;
    }
    return found;
   }
  }
  StoryIndex mainIndex,otherIndex;
  static bool Matches(string live,string text,bool exact){
   string normalized=Normalize(live);
   return exact?normalized==text:normalized.StartsWith(text,StringComparison.Ordinal);
  }
  static object FindParagraph(dynamic doc,int n,string preview,bool changed,StoryIndex index){
   string[] parts=preview.Split('\0');
   preview=parts[0];
   string text=Normalize(preview);
   if(text.Length==0)throw new Exception("Нет фрагмента для точного перехода.");
   bool exact=false;
   int line;
   try{line=index.Locate(text,n,changed,out exact);}
   catch(InvalidOperationException){
    if(parts.Length!=3)throw;
    line=index.ByNeighbors(text,exact,Normalize(parts[1]),Normalize(parts[2]));
    if(line<0)throw;
   }
   catch(Exception){
    object fallback=FindFragment((object)doc,index,preview);
    if(fallback!=null)return fallback;
    throw;
   }
   int pos=index.Position(line);
   // Expand only the paragraph at the estimated character position.
   dynamic content=doc.Content;
   int end=content.End;
   try{
   if(pos<end){
    dynamic candidate=doc.Range(pos,pos);
    candidate.Expand(4); // wdParagraph
    if(Matches((string)candidate.Text,text,exact))return candidate;
   }
   // When field codes shift offsets, let Word move by paragraphs in one call.
   // Never enumerate the global Paragraphs collection on the UI thread.
   foreach(int offset in new int[]{line,n-1}.Distinct()){
    if(offset<0 || (changed && offset!=line))continue;
    dynamic probe=content.Duplicate;
    probe.Collapse(1);
    if(offset>0 && (int)probe.Move(4,offset)!=offset)continue;
    probe.Expand(4);
    if(Matches((string)probe.Text,text,exact))return probe;
   }
   }catch(COMException){ /* Word may reject estimated offsets inside fields. */ }
   object fragment=FindFragment((object)doc,index,preview);
   if(fragment!=null)return fragment;
   throw new Exception("Позиция текста в Word отличается. Используйте «Копировать начало» и Ctrl+F.");
  }
  // Word.Find uses native positions even if fields, tables or drawings shifted offsets.
  // Search only distinctive literal phrases and never wrap into another story.
  static object FindFragment(dynamic doc,StoryIndex index,string preview){
   var phrases=Regex.Matches(preview,@"[\p{L}\p{N}]+(?:[ \t]+[\p{L}\p{N}]+){0,7}")
    .Cast<Match>().Select(m=>m.Value).Where(v=>v.Length>=12 && v.Length<=120)
    .OrderByDescending(v=>v.Length).Take(4);
   var distinct=phrases.Select(p=>new{Phrase=p,Line=index.UniquePart(Normalize(p))}).Where(p=>p.Line>=0).ToList();
   if(distinct.Select(p=>p.Line).Distinct().Count()!=1)return null;
   foreach(var item in distinct){
    string phrase=item.Phrase;
    string part=Normalize(phrase);
    dynamic hit=doc.Content.Duplicate;
    dynamic search=hit.Find;
    search.ClearFormatting();
    string literal=Regex.Replace(phrase,@"[ \t]+","^w");
    if(!(bool)search.Execute(literal,false,false,false,false,false,true,0,false))continue;
    hit.Expand(4);
    if(Normalize((string)hit.Text).Contains(part))return hit;
   }
   return null;
  }
  readonly System.Windows.Forms.Timer jumpTimer=new System.Windows.Forms.Timer{Interval=130};
  Issue pendingJump,lastJump;
  readonly Stopwatch sinceJump=new Stopwatch();
  bool navigating;
  void Jump(){jumpTimer.Stop();pendingJump=null;Navigate(false);}
  void Navigate(bool automatic){
   if(navigating || running)return;
   navigating=true;
   try{
    if(list.SelectedItems.Count!=1){Warn("Выберите одно замечание.");return;}
    string[] f=((Issue)list.SelectedItems[0].Tag).Fields;
    var m=Regex.Match(f[1],@"^(Абзац|Автореферат|Раздел) (\d+)$");
    if(!m.Success){Warn("Общее замечание без привязки к абзацу.");return;}
    bool second=m.Groups[1].Value=="Автореферат";
    string file=second?abstractPath:source;
    detail.Text=String.Join(Environment.NewLine,f);
    dynamic doc=null;
    for(int i=1;i<=app.Documents.Count;i++){
     dynamic candidate=app.Documents[i];
     if(String.Equals((string)candidate.FullName,file,StringComparison.OrdinalIgnoreCase)){doc=candidate;break;}
    }
    if(doc==null)throw new Exception("Откройте в Word файл "+Path.GetFileName(file)+" и повторите переход.");
    bool changed=!(bool)doc.Saved || Stamp(file)!=(second?abstractStamp:stamp);
    int n=int.Parse(m.Groups[2].Value);
    dynamic target=null;
    if(m.Groups[1].Value=="Раздел"){
     if(changed)throw new Exception("Номера разделов могли измениться. Сохраните документ и повторите проверку.");
     target=doc.Sections[n].Range.Duplicate;target.Collapse(1);
    }else{
     StoryIndex index=second?otherIndex:mainIndex;
     if(index==null || changed || index.FromEdits){
      string snapshot=(string)doc.Content.Text;
      if(index==null || index.Snapshot!=snapshot)index=new StoryIndex(snapshot);
      index.FromEdits=changed;
      if(second)otherIndex=index;
      else mainIndex=index;
     }
     string anchor=((Issue)list.SelectedItems[0].Tag).Anchor;
     if(String.IsNullOrWhiteSpace(anchor))anchor=f[3];
     target=FindParagraph((object)doc,n,anchor,changed,index);
     string content=target.Text;int length=content.TrimEnd('\r','\a').Length;
     if(length>0)target.End=(int)target.End-(content.Length-length);
    }
    doc.Activate();target.Select();app.ActiveWindow.ScrollIntoView(target,true);
    // Keep focus in Word so the selected text stays visible.
   }catch(Exception e){
    if(automatic && list.SelectedItems.Count==1)
     detail.Text=e.Message+Environment.NewLine+String.Join(Environment.NewLine,((Issue)list.SelectedItems[0].Tag).Fields);
    else Warn(e.Message);
   }finally{navigating=false;}
  }
 }
}
