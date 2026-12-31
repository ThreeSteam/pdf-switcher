using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Microsoft.Win32;

public class Observable : INotifyPropertyChanged {
 public event PropertyChangedEventHandler PropertyChanged;
 public void Changed(params string[] keys) {foreach(var k in keys) {var h=PropertyChanged;if(h!=null)h(this,new PropertyChangedEventArgs(k));}}
}
public class FileRow : Observable {
 public string Source {get;set;}
 public string Name {get{return Path.GetFileName(Source);}}
 public string Folder {get{return Path.GetDirectoryName(Source);}}
 public string Actual;
 public string Output {get{return Actual??Path.ChangeExtension(Source,".pdf");}}
 public string OutputName {get{return Actual==null&&Planned!=null?Planned:Path.GetFileName(Output);}}
 public string Status {get;private set;}
 public string Detail {get;private set;}
 public string Kind="pending";
 public string Planned;
 public Visibility Idle {get{return Kind=="active"?Visibility.Collapsed:Visibility.Visible;}}
 public Visibility Finished {get{return Kind=="success"?Visibility.Visible:Visibility.Collapsed;}}
 public double Part {get{return Kind=="active"?Stage/6.0:0;}}
 public Visibility InProgress {get{return Kind=="active"?Visibility.Visible:Visibility.Collapsed;}}
 public int Stage {get{return Status=="保存结果"?5:Status.StartsWith("导出")?4:Status=="读取文档"?3:Status=="启动 Word"?2:1;}}
 public string Ink {get{return Look.Color(Kind=="success"?"#1F8A4C":Kind=="error"?"#D70015":Kind=="skipped"?"#A05A00":"#6E6E73");}}
 public void Set(string label,string kind,string detail=null){Status=label;Kind=kind;Detail=detail??label;Changed("Status","Detail","Ink","Part","InProgress","Idle","Finished","Output","OutputName");}
 public void Plan(string name){Planned=name;Changed("OutputName");}
}
public class Converter : Observable {
 public ObservableCollection<FileRow> Files {get;private set;}
 public Window Window;
 DataGrid grid; ComboBox conflict; RadioButton clean,markup; Border surface;
 readonly DispatcherTimer timer=new DispatcherTimer();
 readonly JavaScriptSerializer json=new JavaScriptSerializer();
 readonly Queue<FileRow> queue=new Queue<FileRow>();
 readonly string session=Path.Combine(Path.GetTempPath(),"PDF-Switcher",Guid.NewGuid().ToString("N"));
 Process worker,last; ProcessJob group; FileRow active; string job,mode="auto",message="";
 DateTime started,phaseAt,stopAt; string phase; bool busy,cancelling,overwrite; int total,done,failed,skipped;
 string testDir,ownerJob;
 readonly List<string> errors=new List<string>();
 public bool Busy {get{return busy;}}
 public bool CanEdit {get{return !busy;}}
 public bool CanStart {get{return !busy&&Files.Any(f=>f.Kind!="success");}}
 public bool CanRetry {get{return !busy&&Files.Any(f=>f.Kind=="error");}}
 public double Progress {get{return total==0?0:100.0*done/total;}}
 public string Summary {get{int ok=Files.Count(f=>f.Kind=="success");return ok==0?"":ok+" 份已完成";}}
 public bool HasFiles {get{return Files.Count>0;}}
 public string CountText {get{return Files.Count==0?"":"  "+Files.Count;}}
 public string DropText {get{return Files.Count==0?"拖入文件或文件夹":"继续拖入文件";}}
 public string Message {get{return message;}set{message=value;Changed("Message");}}
 void Notify(){RefreshPreview();Changed("Busy","CanEdit","CanStart","CanRetry","Progress","Summary","HasFiles","CountText","DropText","CanRemove");StopLabel();Arrange(true);}
 T Find<T>(string n) where T:FrameworkElement {return (T)Window.FindName(n);}
 public Converter(){Files=new ObservableCollection<FileRow>();timer.Interval=TimeSpan.FromMilliseconds(160);timer.Tick+=(s,e)=>Poll();}
 public void Wire(Window w) {
  Window=w;w.DataContext=this;Dress();
  w.SizeChanged+=(s,e)=>Arrange(false);
  var area=SystemParameters.WorkArea;
  w.Height=Math.Min(w.Height,area.Height);
  w.Width=Math.Min(w.Width,area.Width);
  w.PreviewDragOver+=(s,e)=>{e.Effects=CanEdit&&e.Data.GetDataPresent(DataFormats.FileDrop)?DragDropEffects.Copy:DragDropEffects.None;e.Handled=true;if(CanEdit)surface.BorderBrush=(Brush)Window.FindResource("Accent");};
  w.DragLeave+=(s,e)=>ResetBorder();
  w.PreviewDrop+=(s,e)=>{ResetBorder();if(CanEdit&&e.Data.GetDataPresent(DataFormats.FileDrop))Add((string[])e.Data.GetData(DataFormats.FileDrop));e.Handled=true;};
  w.Closing+=(s,e)=>{if(busy){if(!Ui.Sheet.Ask(w,veil,"停止转换并关闭？","当前转换和剩余任务会停止，已经生成的 PDF 会保留。","停止并关闭","继续转换")){e.Cancel=true;return;}if(busy)StopOwned();}};
  w.Closed+=(s,e)=>{try{if(last!=null)last.WaitForExit(8000);}catch{}TempFiles.DeleteSession(session);};
  TempFiles.DeleteOldSessions(Path.GetDirectoryName(session));
 }
 // Connects the controls of the current look. Runs again after the look changes.
 void Dress() {
  var w=Window;grid=Find<DataGrid>("FilesGrid");surface=Find<Border>("DropSurface");clean=Find<RadioButton>("Clean");markup=Find<RadioButton>("Markup");conflict=Find<ComboBox>("Conflict");
  grid.SelectionChanged+=(s,e)=>RefreshPreview();
  conflict.SelectionChanged+=(s,e)=>RefreshPreview();
  RefreshPreview();
  Find<Button>("LookSwitch").Click+=(s,e)=>SwitchLook();Arrange(false);
  veil=Find<Border>("Veil");Ui.Motion.Segments(Find<Border>("ModeThumb"),Find<RadioButton>("Follow"),clean,markup);
  grid.LoadingRow+=(s,e)=>{if(DateTime.Now<appear)Ui.Motion.Rise(e.Row,8,Math.Min(e.Row.GetIndex(),8)*40);};
  Find<Button>("Add").Click+=(s,e)=>{var d=new OpenFileDialog{Multiselect=true,Filter="Word 文档|*.docx;*.doc;*.docm",Title="添加要转换的文件"};if(d.ShowDialog(w)==true)Add(d.FileNames);};
  Find<Button>("Remove").Click+=(s,e)=>Remove();
  grid.PreviewKeyDown+=(s,e)=>{if(e.Key==Key.Delete&&CanEdit){Remove();e.Handled=true;}};
  Find<Button>("Clear").Click+=(s,e)=>{if(CanEdit){Files.Clear();done=total=0;Message="";Notify();}};
  Find<Button>("Start").Click+=(s,e)=>Begin(false);
  Find<Button>("Retry").Click+=(s,e)=>Begin(true);
  Find<Button>("Stop").Click+=(s,e)=>{
   if(!busy||(DateTime.Now-stopAt).TotalMilliseconds<700)return; // A double click must not end the current file.
   if(queue.Count==0){EndCurrent();return;}
   stopAt=DateTime.Now;cancelling=true;foreach(var f in queue)f.Set("已取消","pending");queue.Clear();StopLabel();Message="将在当前文件转换完成后停止。";};
  StopLabel();
  Find<Button>("OpenPdf").Click+=(s,e)=>OpenPdf();
  Find<Button>("OpenFolder").Click+=(s,e)=>OpenFolder();
  grid.MouseDoubleClick+=(s,e)=>{var f=grid.SelectedItem as FileRow;if(f!=null){if(f.Kind=="error")Alert("转换失败详情",f.Detail);else if(f.Kind=="success"||f.Kind=="skipped")OpenPdf();else OpenFolder();}};
 }
 void SwitchLook() {
  if(!CanEdit)return;
  int choice=conflict.SelectedIndex;bool plain=clean.IsChecked==true,marked=markup.IsChecked==true;var picked=grid.SelectedItems.Cast<object>().ToArray();
  string error=Look.Switch(Window,"MainWindow.xaml",false,()=>{
   Find<ComboBox>("Conflict").SelectedIndex=choice;if(plain)Find<RadioButton>("Clean").IsChecked=true;if(marked)Find<RadioButton>("Markup").IsChecked=true;
   Dress();Window.UpdateLayout();grid.SelectedItems.Clear();foreach(var item in picked)grid.SelectedItems.Add(item);RefreshPreview();
  });
  if(error!=null)Alert("未能保存界面选择",error);
 }
    Border veil;DateTime appear;
    // With nothing left to cancel, the same button ends the file being converted.
 void StopLabel(){var b=Window==null?null:Find<Button>("Stop");if(b==null)return;bool last=queue.Count==0;b.Content=last?"立即终止":"取消剩余";b.ToolTip=last?"立即停止当前文件，不生成它的 PDF":"完成当前文件后停止";}
 void EndCurrent(){
  if(File.Exists(job+".ready")||File.Exists(job+".result")){Poll();return;}
  cancelling=true;StopOwned();last=worker;worker=null;
  active.Set("已终止","pending","已终止转换，未生成 PDF。");Finish();
 }
 // Word that keeps computing is working on a large file; Word that stays idle is stuck, usually behind a hidden prompt.
 public double IdleLimit=180,PhaseLimit=3600;DateTime moveAt;double moveCpu;string movePhase;
 double WordCpu(){
  try{var owner=Read(ownerJob+".owner");using(var p=Process.GetProcessById(Convert.ToInt32(owner["Id"])))return p.StartTime.Ticks==Convert.ToInt64(owner["Ticks"])?p.TotalProcessorTime.TotalSeconds:-1;}
  catch{return -1;}
 }
 bool Stuck(){
  if(movePhase!=job+phase){movePhase=job+phase;moveAt=DateTime.Now;moveCpu=WordCpu();return false;}
  if((DateTime.Now-moveAt).TotalSeconds<=IdleLimit)return false;
  double cpu=WordCpu();
  if(cpu<0||cpu-Math.Max(0,moveCpu)<IdleLimit/120||(DateTime.Now-phaseAt).TotalSeconds>PhaseLimit)return true;
  moveCpu=cpu;moveAt=DateTime.Now;return false;
 }
    // The drop area fills the page until files are added, then makes room for the list.
    void Arrange(bool animate){
        if(surface==null)return;double height=Window.ActualHeight>0?Window.ActualHeight:Window.Height;
        Find<DockPanel>("ListHead").Visibility=Files.Count==0?Visibility.Collapsed:Visibility.Visible;
        Ui.Motion.Height(surface,Files.Count==0?Math.Max(280,height-206):132,animate);
    }
    Window Notice(string title,string text,bool success){return Ui.Sheet.Create(Window,veil,title,text,success);}
    void Alert(string title,string text){Notice(title,text,false).ShowDialog();}
 void ResetBorder(){surface.BorderBrush=Look.Fluent?Look.Brush("CardStroke"):Brushes.Transparent;}
 void Remove(){if(!CanEdit)return;foreach(var f in grid.SelectedItems.Cast<FileRow>().ToArray())Files.Remove(f);Notify();}
 static bool Supported(string p){return new[]{".doc",".docx",".docm"}.Contains(Path.GetExtension(p).ToLowerInvariant())&&!Path.GetFileName(p).StartsWith("~$");}
 public void Add(IEnumerable<string> paths) {
  if(busy)return;int ignored=0,duplicates=0,added=0;
  foreach(string input in paths) {
   try {
    bool folderInput=Directory.Exists(input);var items=folderInput?Directory.GetFiles(input):new[]{input};
    foreach(var path in items){
     if(!File.Exists(path)||!Supported(path)){if(!folderInput)ignored++;continue;}
     string full=Path.GetFullPath(path);
     if(Files.Any(existing=>string.Equals(existing.Source,full,StringComparison.OrdinalIgnoreCase))){duplicates++;continue;}
     var f=new FileRow{Source=full};f.Set(File.Exists(f.Output)?"已有同名 PDF":"待转换","pending");Files.Add(f);added++;
    }
   }catch(Exception ex){Message="添加失败："+ex.Message;}
  }
  appear=DateTime.Now.AddMilliseconds(700);
  if(grid.SelectedItem==null&&Files.Count>0)grid.SelectedIndex=0;
  Message=duplicates+ignored==0&&added>0?"":"已添加 "+added+" 份"+(duplicates>0?"，去重 "+duplicates+" 份":"")+(ignored>0?"，忽略 "+ignored+" 个不支持的文件":"")+"。";Notify();
 }
 public void Begin(bool retry) {
  if(busy)return;
  var selected=Files.Where(f=>retry?f.Kind=="error":f.Kind!="success").ToArray();
  if(selected.Length==0){Message="请先添加 Word 文档。";return;}
  // Two sources with one PDF name cannot both preserve their name. Require a choice.
  var collision=selected.GroupBy(f=>f.Output,StringComparer.OrdinalIgnoreCase).FirstOrDefault(g=>g.Count()>1);
  if(collision!=null&&conflict.SelectedIndex!=2){Message="输出名称重复，请选择自动编号或移除其中一份："+Path.GetFileName(collision.Key);if(testDir==null)Alert("同名文件",Message);return;}
  errors.Clear();
  overwrite=conflict.SelectedIndex==1;mode=clean.IsChecked==true?"clean":markup.IsChecked==true?"markup":"auto";
  Directory.CreateDirectory(session);
  foreach(var name in new[]{"ConvertWorker.ps1","WordNative.ps1"})using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream(name))using(var file=File.Create(Path.Combine(session,name)))stream.CopyTo(file);
  queue.Clear();foreach(var f in selected){f.Set("等待转换","pending");queue.Enqueue(f);}
  done=failed=skipped=0;total=selected.Length;busy=true;cancelling=false;Notify();Next();if(busy)timer.Start();
 }
 void Next(){
  if(queue.Count==0){Finish();return;}
  string previous=job;active=queue.Dequeue();StopLabel();job=Path.Combine(session,Guid.NewGuid().ToString("N")+".json");
  try{
   File.WriteAllText(job,json.Serialize(new{Source=active.Source,Overwrite=overwrite,Review=mode,More=queue.Count>0,Numbered=conflict.SelectedIndex==2}),new UTF8Encoding(true));
   if(worker!=null){SendNext(previous,job);}else{
   ownerJob=job;
   var exe=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System),@"WindowsPowerShell\v1.0\powershell.exe");
   worker=Process.Start(new ProcessStartInfo(exe,"-NoProfile -STA -ExecutionPolicy Bypass -File \""+Path.Combine(session,"ConvertWorker.ps1")+"\" -JobFile \""+job+"\""){UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=session});
   group=new ProcessJob(worker);
   }
   started=phaseAt=DateTime.Now;phase="准备转换";active.Set(phase,"active");
  }catch(Exception ex){StopOwned();Complete(ex.Message,false,"");}
 }
 Dictionary<string,object> Read(string path){using(var s=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))using(var r=new StreamReader(s,Encoding.UTF8))return json.Deserialize<Dictionary<string,object>>(r.ReadToEnd());}
 void SendNext(string current,string next){
  File.WriteAllText(current+".tmp",next);
  File.Move(current+".tmp",current+".next");
 }
 void Poll(){
  if(!busy||worker==null)return;
  try {
   bool ready=File.Exists(job+".ready");
   if(!worker.HasExited&&!ready){
    // A failed read keeps the last known phase; it must never restart the timeout from the job start.
    try{var p=Read(job+".phase");var at=DateTimeOffset.Parse(Convert.ToString(p["At"])).LocalDateTime;phase=Convert.ToString(p["Phase"]);phaseAt=at;}catch{}
    active.Set(phase,"active");Message=(cancelling?"取消剩余中 · ":"")+"正在转换 "+(done+1)+" / "+total+" · "+active.Name+" · "+(int)(DateTime.Now-started).TotalSeconds+" 秒";
    if(Stuck()){StopOwned();Complete("转换超时（"+phase+"），可关闭文档中的提示窗口后重试。",false,"");}return;
   }
   ready=File.Exists(job+".ready");
   var r=Read(job+(ready?".ready":".result"));
   if(ready&&queue.Count==0)SendNext(job,"");
   if(Convert.ToBoolean(r["Success"]))active.Actual=Convert.ToString(r["Output"]);
   bool skip=Convert.ToBoolean(r["Skipped"]);Complete(Convert.ToBoolean(r["Success"])||skip?null:Convert.ToString(r["Error"]),skip,Convert.ToString(r["Mode"]));
  }catch(Exception ex){StopOwned();Complete("转换进程异常："+ex.Message,false,"");}
 }
 void Complete(string error,bool skip,string resultMode){
  if(worker!=null&&(error!=null||worker.HasExited||queue.Count==0)){last=worker;worker=null;}
  active.Set(error!=null?"转换失败":skip?"已跳过":"已完成 · "+resultMode,error!=null?"error":skip?"skipped":"success",error??(skip?"同名 PDF 已存在，未覆盖。":active.Output));
  if(error!=null){failed++;errors.Add(active.Source+"\n"+error);}if(skip)skipped++;done++;Notify();Next();
 }
 void StopOwned(){
  if(group!=null)group.Kill();
  try{if(worker!=null&&!worker.HasExited){worker.Kill();worker.WaitForExit(2000);}}catch{}
  try{var owner=Read(ownerJob+".owner");using(var p=Process.GetProcessById(Convert.ToInt32(owner["Id"])))if(p.ProcessName.Equals("WINWORD",StringComparison.OrdinalIgnoreCase)&&p.StartTime.Ticks==Convert.ToInt64(owner["Ticks"]))p.Kill();}catch{}
  TempFiles.DeleteOutput(job);if(active!=null)TempFiles.DeleteLock(active.Source,started);
 }
 void Finish(){
  timer.Stop();busy=false;Message=(cancelling?"已停止":"转换完成")+"：成功 "+(done-failed-skipped)+"，跳过 "+skipped+"，失败 "+failed+"。";Notify();
  var first=Files.FirstOrDefault(f=>f.Kind=="success");if(first!=null)grid.SelectedItem=first;
  if(testDir==null&&failed>0)Alert("转换结果",Message+"\n\n"+string.Join("\n\n",errors.Take(4))+(failed>4?"\n其余失败详情请双击对应行查看。":"")+"\n\n可点击「重试失败」。");
  if(testDir!=null){File.WriteAllText(Path.Combine(testDir,"result.json"),json.Serialize(new{Total=total,Done=done,Failed=failed,Skipped=skipped,Statuses=Files.Select(f=>f.Status).ToArray(),Details=Files.Select(f=>f.Detail).ToArray()}));Program.ExitCode=failed>0?1:0;Window.Close();}
 }
 public string PreviewName {get;private set;}
 public bool CanOpen {get;private set;}
 public bool HasSelection {get{return grid!=null&&grid.SelectedItem!=null;}}
 public bool CanRemove {get{return !busy&&HasSelection;}}
 void RefreshPreview(){
  var f=grid.SelectedItem as FileRow;
  CanOpen=f!=null&&(f.Kind=="success"||f.Kind=="skipped")&&File.Exists(f.Output);
  PreviewName=f==null?"与 Word 文档同名，扩展名为 .pdf":f.OutputName;
  if(f!=null&&conflict.SelectedIndex==2&&f.Actual==null&&f.Kind!="skipped"){
   int n=2;
   while(File.Exists(Path.Combine(f.Folder,PreviewName)))PreviewName=Path.GetFileNameWithoutExtension(f.Source)+" ("+(n++)+").pdf";
  }
  if(f!=null&&f.Actual==null)f.Plan(PreviewName);
  Changed("HasSelection","CanRemove","CanOpen");
 }
 void OpenPdf(){
  var f=grid.SelectedItem as FileRow;
  if(f==null||(f.Kind!="success"&&f.Kind!="skipped")||!File.Exists(f.Output)){Message="请选择已有 PDF 的完成或跳过行。";return;}
  try{Process.Start(new ProcessStartInfo(f.Output){UseShellExecute=true});}catch(Exception ex){Message=ex.Message;}
 }
 void OpenFolder(){var f=grid.SelectedItem as FileRow;if(f==null)f=Files.FirstOrDefault();if(f==null){Message="请先选择一份文件。";return;}try{Process.Start("explorer.exe","/select,\""+(File.Exists(f.Output)?f.Output:f.Source)+"\"");}catch(Exception ex){Message=ex.Message;}}
 public void Test(string dir,string option){testDir=dir;Add(Directory.GetFiles(dir));if(option=="numbered")conflict.SelectedIndex=2;if(option=="overwrite")conflict.SelectedIndex=1;if(option=="clean")clean.IsChecked=true;if(option=="markup")markup.IsChecked=true;Begin(false);if(!busy){File.WriteAllText(Path.Combine(dir,"test-error.txt"),Message);Program.ExitCode=1;Window.Close();}}
}
// Ties a worker and the Word instance it starts together, so both end even if this program is killed.
sealed class ProcessJob {
    [StructLayout(LayoutKind.Sequential)] struct Limits {
        public long ProcessTime,JobTime; public uint Flags; public UIntPtr MinSet,MaxSet; public uint Active; public UIntPtr Affinity; public uint Priority,Scheduling;
        public ulong Io1,Io2,Io3,Io4,Io5,Io6; public UIntPtr ProcessMemory,JobMemory,PeakProcess,PeakJob;
    }
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode)] static extern IntPtr CreateJobObject(IntPtr security,string name);
    [DllImport("kernel32.dll")] static extern bool SetInformationJobObject(IntPtr job,int kind,ref Limits limits,int size);
    [DllImport("kernel32.dll")] static extern bool AssignProcessToJobObject(IntPtr job,IntPtr process);
    [DllImport("kernel32.dll")] static extern bool TerminateJobObject(IntPtr job,uint code);
    // The handle stays open until the program exits: closing it earlier could cut off Word while it is quitting.
    readonly IntPtr handle=CreateJobObject(IntPtr.Zero,null);
    public ProcessJob(Process process) {
        var limits=new Limits {Flags=0x2000};
        SetInformationJobObject(handle,9,ref limits,Marshal.SizeOf(typeof(Limits)));
        AssignProcessToJobObject(handle,process.Handle);
    }
    public void Kill() {TerminateJobObject(handle,1);}
}
static class TempFiles {
    // The worker records its temporary output so a forced stop can remove it.
    public static void DeleteOutput(string job) {
        try {
            string file=File.ReadAllText(job+".temp").Trim();
            if(!Regex.IsMatch(Path.GetFileName(file),@"^~(rl|ps)-[0-9a-f]{8}\.(docx|txt|pdf)$"))return;
            for(int i=0;i<20&&File.Exists(file);i++){try{File.Delete(file);}catch{System.Threading.Thread.Sleep(50);}}
        } catch {}
    }
    // Word marks an open document with a hidden ~$ file and removes it on closing. A stopped Word cannot; one still in use stays, because it is locked.
    public static void DeleteLock(string source,DateTime since) {
        string name=Path.GetFileName(source);int cut=Math.Max(0,Math.Min(2,Path.GetFileNameWithoutExtension(source).Length-6));
        var file=new FileInfo(Path.Combine(Path.GetDirectoryName(source),"~$"+name.Substring(cut)));
        try{for(int i=0;i<10&&file.Exists&&file.CreationTime>=since&&file.Length<=1024;i++){try{file.Delete();}catch{System.Threading.Thread.Sleep(50);}file.Refresh();}}catch{}
    }
    public static void DeleteSession(string session) {
        // A worker that was just stopped can hold its working folder for a moment.
        for(int i=0;i<20&&Directory.Exists(session);i++){try{Directory.Delete(session,true);}catch{System.Threading.Thread.Sleep(50);}}
    }
    // Sessions left behind by a crash hold document paths. Every batch writes new files, so an active one is never this old.
    public static void DeleteOldSessions(string root) {
        System.Threading.ThreadPool.QueueUserWorkItem(state=>{
            try {
                foreach(string dir in Directory.GetDirectories(root))
                    if(Regex.IsMatch(Path.GetFileName(dir),"^[0-9a-f]{32}$")&&Directory.GetLastWriteTimeUtc(dir)<DateTime.UtcNow.AddDays(-7))DeleteSession(dir);
            } catch {}
        });
    }
}
public static class Program {
 public static int ExitCode;
 [DllImport("dwmapi.dll")]static extern int DwmSetWindowAttribute(IntPtr hwnd,int attr,ref int value,int size);
 [STAThread]public static int Main(string[] args){
  try {
   var app=new Application();var asm=Assembly.GetExecutingAssembly();
   app.Resources=(ResourceDictionary)Ui.Motion.Load("Theme.xaml");
   var window=(Window)Ui.Motion.Load("MainWindow.xaml");Look.Frame(window,false);
   using(var icon=asm.GetManifestResourceStream("App.ico")){
    var decoder=new IconBitmapDecoder(icon,BitmapCreateOptions.PreservePixelFormat,BitmapCacheOption.OnLoad);
    window.Icon=decoder.Frames[0];
   }
   var model=new Converter();model.Wire(window);
   window.SourceInitialized+=(s,e)=>{try{int rounded=2;DwmSetWindowAttribute(new WindowInteropHelper(window).Handle,33,ref rounded,4);}catch{}};
   bool shown=false; // Raised again when the look changes; only the first time counts.
            window.ContentRendered+=(s,e)=>{if(shown)return;shown=true;
    if(args.Length>1&&args[0]=="--test"){model.Test(args[1],args.Length>2?args[2]:"auto");return;}
    if(args.Length>1&&args[0]=="--preview"){
     if(args.Length>2){if(args[2]=="--small"){window.Width=window.MinWidth;window.Height=window.MinHeight;model.Add(args.Skip(3));}else model.Add(args.Skip(2));}var t=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(800)};t.Tick+=(a,b)=>{t.Stop();Screenshot(window,args[1]);window.Close();};t.Start();return;
    }
    if(args.Length>0)model.Add(args.Where(p=>File.Exists(p)||Directory.Exists(p)));
   };
   app.Run(window);return ExitCode;
  }catch(Exception ex){File.WriteAllText(Path.Combine(Path.GetTempPath(),"PDF-Switcher-error.txt"),ex.ToString());if(args.Length==0)MessageBox.Show(ex.Message,"PDF Switcher 启动失败");return 1;}
 }
 static void Screenshot(Window window,string file){window.UpdateLayout();var b=new RenderTargetBitmap((int)window.ActualWidth,(int)window.ActualHeight,96,96,PixelFormats.Pbgra32);b.Render(window);var p=new PngBitmapEncoder();p.Frames.Add(BitmapFrame.Create(b));using(var s=File.Create(file))p.Save(s);}
}
