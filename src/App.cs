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
 public string OutputName {get{return Path.GetFileName(Output);}}
 public string Status {get;private set;}
 public string Detail {get;private set;}
 public string Kind="pending";
 public Visibility InProgress {get{return Kind=="active"?Visibility.Visible:Visibility.Collapsed;}}
 public int Stage {get{return Status=="保存结果"?5:Status.StartsWith("导出")?4:Status=="读取文档"?3:Status=="启动 Word"?2:1;}}
 public string Badge {get{return Kind=="success"?"#EAF6EF":Kind=="error"?"#FFF0EF":Kind=="skipped"?"#FFF6E6":"#EEF3FB";}}
 public string Ink {get{return Kind=="success"?"#248452":Kind=="error"?"#CA534A":Kind=="skipped"?"#A77828":"#53749D";}}
 public void Set(string label,string kind,string detail=null){Status=label;Kind=kind;Detail=detail??label;Changed("Status","Detail","Badge","Ink","Stage","InProgress","Output","OutputName");}
}
public class Converter : Observable {
 public ObservableCollection<FileRow> Files {get;private set;}
 public Window Window;
 DataGrid grid; ComboBox conflict; RadioButton clean,markup; Border surface;
 readonly DispatcherTimer timer=new DispatcherTimer();
 readonly JavaScriptSerializer json=new JavaScriptSerializer();
 readonly Queue<FileRow> queue=new Queue<FileRow>();
 readonly string session=Path.Combine(Path.GetTempPath(),"PDF-Switcher",Guid.NewGuid().ToString("N"));
 Process worker; FileRow active; string job,mode="auto",message="准备好文档后，就可以开始了。";
 DateTime started; bool busy,cancelling,overwrite; int total,done,failed,skipped;
 string testDir,ownerJob;
 readonly List<string> errors=new List<string>();
 public bool Busy {get{return busy;}}
 public bool CanEdit {get{return !busy;}}
 public bool CanStart {get{return !busy&&Files.Any(f=>f.Kind!="success");}}
 public bool CanRetry {get{return !busy&&Files.Any(f=>f.Kind=="error");}}
 public double Progress {get{return total==0?0:100.0*done/total;}}
 public string Summary {get{return Files.Count+" 份文档  ·  "+Files.Count(f=>f.Kind=="success")+" 份已完成";}}
 public string Message {get{return message;}set{message=value;Changed("Message");}}
 void Notify(){RefreshPreview();Changed("Busy","CanEdit","CanStart","CanRetry","Progress","Summary");}
 T Find<T>(string n) where T:FrameworkElement {return (T)Window.FindName(n);}
 public Converter(){Files=new ObservableCollection<FileRow>();timer.Interval=TimeSpan.FromMilliseconds(160);timer.Tick+=(s,e)=>Poll();}
 public void Wire(Window w) {
  Window=w;w.DataContext=this;grid=Find<DataGrid>("FilesGrid");surface=Find<Border>("DropSurface");clean=Find<RadioButton>("Clean");markup=Find<RadioButton>("Markup");conflict=Find<ComboBox>("Conflict");
  grid.SelectionChanged+=(s,e)=>RefreshPreview();
  conflict.SelectionChanged+=(s,e)=>RefreshPreview();
  RefreshPreview();
  var layout=Find<Grid>("Layout");
  w.SizeChanged+=(s,e)=>{
   bool compact=e.NewSize.Height<760;
   layout.Margin=compact?new Thickness(20,8,20,10):new Thickness(28,20,28,22);
   layout.RowDefinitions[1].Height=new GridLength(compact?0:44);
   Find<TextBlock>("Intro").Visibility=compact?Visibility.Collapsed:Visibility.Visible;
  };
  var area=SystemParameters.WorkArea;
  w.Height=Math.Min(w.Height,area.Height);
  w.Width=Math.Min(w.Width,area.Width);
  w.PreviewDragOver+=(s,e)=>{e.Effects=CanEdit&&e.Data.GetDataPresent(DataFormats.FileDrop)?DragDropEffects.Copy:DragDropEffects.None;e.Handled=true;surface.BorderBrush=new SolidColorBrush(Color.FromRgb(37,99,235));};
  w.DragLeave+=(s,e)=>ResetBorder();
  w.PreviewDrop+=(s,e)=>{ResetBorder();if(CanEdit&&e.Data.GetDataPresent(DataFormats.FileDrop))Add((string[])e.Data.GetData(DataFormats.FileDrop));e.Handled=true;};
  Find<Button>("Add").Click+=(s,e)=>{var d=new OpenFileDialog{Multiselect=true,Filter="Word 文档|*.docx;*.doc;*.docm",Title="添加要转换的文件"};if(d.ShowDialog(w)==true)Add(d.FileNames);};
  Find<Button>("Remove").Click+=(s,e)=>Remove();
  grid.PreviewKeyDown+=(s,e)=>{if(e.Key==Key.Delete&&CanEdit){Remove();e.Handled=true;}};
  Find<Button>("Clear").Click+=(s,e)=>{if(CanEdit){Files.Clear();done=total=0;Message="已清空，可以添加下一组文件。";Notify();}};
  Find<Button>("Start").Click+=(s,e)=>Begin(false);
  Find<Button>("Retry").Click+=(s,e)=>Begin(true);
  Find<Button>("Stop").Click+=(s,e)=>{cancelling=true;foreach(var f in queue)f.Set("已取消","pending");queue.Clear();Message="将在当前文件转换完成后停止。";};
  Find<Button>("OpenPdf").Click+=(s,e)=>OpenPdf();
  Find<Button>("OpenFolder").Click+=(s,e)=>OpenFolder();
  grid.MouseDoubleClick+=(s,e)=>{var f=grid.SelectedItem as FileRow;if(f!=null){if(f.Kind=="error")Alert("转换失败详情",f.Detail);else if(f.Kind=="success"||f.Kind=="skipped")OpenPdf();else OpenFolder();}};
  w.Closing+=(s,e)=>{if(busy){if(MessageBox.Show(w,"关闭后将停止当前转换及剩余任务。已经生成的 PDF 会保留。","关闭 PDF Switcher",MessageBoxButton.OKCancel)==MessageBoxResult.Cancel){e.Cancel=true;return;}StopOwned();}};
 }
    Window Notice(string title,string text,bool success){
        var dialog=new Window {Owner=Window,WindowStartupLocation=WindowStartupLocation.CenterOwner,
            Title=title,Width=480,SizeToContent=SizeToContent.Height,ResizeMode=ResizeMode.NoResize,
            WindowStyle=WindowStyle.None,AllowsTransparency=true,ShowInTaskbar=false,
            Background=Brushes.Transparent,FontFamily=Window.FontFamily,Foreground=Window.Foreground,Icon=Window.Icon};
        var panel=new StackPanel {Margin=new Thickness(26,24,26,22)};
        var header=new StackPanel {Orientation=Orientation.Horizontal};
        var accent=success?(Brush)Window.FindResource("Accent"):new SolidColorBrush(Color.FromRgb(196,72,60));
        header.Children.Add(new Border {Width=38,Height=38,CornerRadius=new CornerRadius(19),
            Background=new SolidColorBrush(success?Color.FromRgb(232,241,255):Color.FromRgb(255,239,236)),
            Child=new TextBlock {FontFamily=new FontFamily("Segoe MDL2 Assets"),Text=success?"\uE73E":"\uE7BA",
                FontSize=19,Foreground=accent,HorizontalAlignment=HorizontalAlignment.Center,VerticalAlignment=VerticalAlignment.Center}});
        header.Children.Add(new TextBlock {Text=title,FontSize=20,FontWeight=FontWeights.SemiBold,
            VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(14,0,0,0)});
        panel.Children.Add(header);
        panel.Children.Add(new ScrollViewer {MaxHeight=240,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,Margin=new Thickness(0,18,0,22),
            Content=new TextBlock {Text=text,Foreground=new SolidColorBrush(Color.FromRgb(76,95,124)),TextWrapping=TextWrapping.Wrap,FontSize=14,LineHeight=23}});
        var ok=new Button {Content=success?"完成":"知道了",IsDefault=true,IsCancel=true,Width=102,HorizontalAlignment=HorizontalAlignment.Right,Style=(Style)Window.FindResource("Primary")};
        ok.Click+=(s,e)=>dialog.Close();
        panel.Children.Add(ok);
        dialog.Content=new Border {Style=(Style)Window.FindResource("Card"),Margin=new Thickness(18),Child=panel};
        return dialog;
    }
    void Alert(string title,string text){Notice(title,text,false).ShowDialog();}
 void ResetBorder(){surface.BorderBrush=new SolidColorBrush(Color.FromRgb(220,229,242));}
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
  if(grid.SelectedItem==null&&Files.Count>0)grid.SelectedIndex=0;
  Message="已添加 "+added+" 份文档"+(duplicates>0?"，去重 "+duplicates+" 份":"")+(ignored>0?"，忽略 "+ignored+" 个不支持的文件":"")+"。点击开始转换。";Notify();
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
  string previous=job;active=queue.Dequeue();job=Path.Combine(session,Guid.NewGuid().ToString("N")+".json");
  try{
   File.WriteAllText(job,json.Serialize(new{Source=active.Source,Overwrite=overwrite,Review=mode,More=queue.Count>0,Numbered=conflict.SelectedIndex==2}),new UTF8Encoding(true));
   if(worker!=null){SendNext(previous,job);}else{
   ownerJob=job;
   var exe=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System),@"WindowsPowerShell\v1.0\powershell.exe");
   worker=Process.Start(new ProcessStartInfo(exe,"-NoProfile -STA -ExecutionPolicy Bypass -File \""+Path.Combine(session,"ConvertWorker.ps1")+"\" -JobFile \""+job+"\""){UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=session});
   }
   started=DateTime.Now;active.Set("准备转换","active");
  }catch(Exception ex){StopOwned();Complete(ex.Message,false,"");}
 }
 Dictionary<string,object> Read(string path){return json.Deserialize<Dictionary<string,object>>(File.ReadAllText(path,Encoding.UTF8));}
 void SendNext(string current,string next){
  File.WriteAllText(current+".tmp",next);
  File.Move(current+".tmp",current+".next");
 }
 void Poll(){
  if(!busy||worker==null)return;
  try {
   bool ready=File.Exists(job+".ready");
   if(!worker.HasExited&&!ready){
    string phase="准备转换";DateTime at=started;
    try{var p=Read(job+".phase");phase=Convert.ToString(p["Phase"]);at=DateTimeOffset.Parse(Convert.ToString(p["At"])).LocalDateTime;}catch{}
    active.Set(phase,"active");Message=(cancelling?"取消剩余中 · ":"")+"正在转换 "+(done+1)+" / "+total+" · "+active.Name+" · "+(int)(DateTime.Now-started).TotalSeconds+" 秒";
    if((DateTime.Now-at).TotalSeconds>180){StopOwned();Complete("转换超时（"+phase+"），可关闭文档中的提示窗口后重试。",false,"");}return;
   }
   ready=File.Exists(job+".ready");
   var r=Read(job+(ready?".ready":".result"));
   if(ready&&queue.Count==0)SendNext(job,"");
   if(Convert.ToBoolean(r["Success"]))active.Actual=Convert.ToString(r["Output"]);
   bool skip=Convert.ToBoolean(r["Skipped"]);Complete(Convert.ToBoolean(r["Success"])||skip?null:Convert.ToString(r["Error"]),skip,Convert.ToString(r["Mode"]));
  }catch(Exception ex){StopOwned();Complete("转换进程异常："+ex.Message,false,"");}
 }
 void Complete(string error,bool skip,string resultMode){
  if(worker!=null&&(error!=null||worker.HasExited||queue.Count==0)){worker.Dispose();worker=null;}
  active.Set(error!=null?"转换失败":skip?"已跳过":"已完成 · "+resultMode,error!=null?"error":skip?"skipped":"success",error??(skip?"同名 PDF 已存在，未覆盖。":active.Output));
  if(error!=null){failed++;errors.Add(active.Source+"\n"+error);}if(skip)skipped++;done++;Notify();Next();
 }
 void StopOwned(){
  try{if(worker!=null&&!worker.HasExited){worker.Kill();worker.WaitForExit(2000);}}catch{}
  try{var owner=Read(ownerJob+".owner");using(var p=Process.GetProcessById(Convert.ToInt32(owner["Id"])))if(p.ProcessName.Equals("WINWORD",StringComparison.OrdinalIgnoreCase)&&p.StartTime.Ticks==Convert.ToInt64(owner["Ticks"]))p.Kill();}catch{}
 }
 void Finish(){
  timer.Stop();busy=false;Message=(cancelling?"已停止":"转换完成")+"：成功 "+(done-failed-skipped)+"，跳过 "+skipped+"，失败 "+failed+"。";Notify();
  var first=Files.FirstOrDefault(f=>f.Kind=="success");if(first!=null)grid.SelectedItem=first;
  if(testDir==null&&failed>0)Alert("转换结果",Message+"\n\n"+string.Join("\n\n",errors.Take(4))+(failed>4?"\n其余失败详情请双击对应行查看。":"")+"\n\n可点击「重试失败」。");
  if(testDir!=null){File.WriteAllText(Path.Combine(testDir,"result.json"),json.Serialize(new{Total=total,Done=done,Failed=failed,Skipped=skipped,Statuses=Files.Select(f=>f.Status).ToArray(),Details=Files.Select(f=>f.Detail).ToArray()}));Program.ExitCode=failed>0?1:0;Window.Close();}
 }
 public string PreviewName {get;private set;}
 public string PreviewFolder {get;private set;}
 public bool CanOpen {get;private set;}
 public bool HasSelection {get{return grid!=null&&grid.SelectedItem!=null;}}
 void RefreshPreview(){
  var f=grid.SelectedItem as FileRow;
  CanOpen=f!=null&&(f.Kind=="success"||f.Kind=="skipped")&&File.Exists(f.Output);
  PreviewName=f==null?"与 Word 文档同名，扩展名为 .pdf":f.OutputName;
  PreviewFolder=f==null?"保存在原文件夹，不创建子文件夹":f.Folder;
  if(f!=null&&conflict.SelectedIndex==2&&f.Actual==null&&f.Kind!="skipped"){
   int n=2;
   while(File.Exists(Path.Combine(f.Folder,PreviewName)))PreviewName=Path.GetFileNameWithoutExtension(f.Source)+" ("+(n++)+").pdf";
  }
  Changed("PreviewName","PreviewFolder","HasSelection","CanOpen");
 }
 void OpenPdf(){
  var f=grid.SelectedItem as FileRow;
  if(f==null||(f.Kind!="success"&&f.Kind!="skipped")||!File.Exists(f.Output)){Message="请选择已有 PDF 的完成或跳过行。";return;}
  try{Process.Start(new ProcessStartInfo(f.Output){UseShellExecute=true});}catch(Exception ex){Message=ex.Message;}
 }
 void OpenFolder(){var f=grid.SelectedItem as FileRow;if(f==null)f=Files.FirstOrDefault();if(f==null){Message="请先选择一份文件。";return;}try{Process.Start("explorer.exe","/select,\""+(File.Exists(f.Output)?f.Output:f.Source)+"\"");}catch(Exception ex){Message=ex.Message;}}
 public void Test(string dir,string option){testDir=dir;Add(Directory.GetFiles(dir));if(option=="numbered")conflict.SelectedIndex=2;if(option=="overwrite")conflict.SelectedIndex=1;if(option=="clean")clean.IsChecked=true;if(option=="markup")markup.IsChecked=true;Begin(false);if(!busy){File.WriteAllText(Path.Combine(dir,"test-error.txt"),Message);Program.ExitCode=1;Window.Close();}}
}
public static class Program {
 public static int ExitCode;
 [DllImport("dwmapi.dll")]static extern int DwmSetWindowAttribute(IntPtr hwnd,int attr,ref int value,int size);
 [STAThread]public static int Main(string[] args){
  try {
   var app=new Application();var asm=Assembly.GetExecutingAssembly();
   using(var s=asm.GetManifestResourceStream("Theme.xaml"))app.Resources=(ResourceDictionary)XamlReader.Load(s);
   Window window;using(var s=asm.GetManifestResourceStream("MainWindow.xaml"))window=(Window)XamlReader.Load(s);
   using(var icon=asm.GetManifestResourceStream("App.ico")){
    var decoder=new IconBitmapDecoder(icon,BitmapCreateOptions.PreservePixelFormat,BitmapCacheOption.OnLoad);
    window.Icon=decoder.Frames[0];
   }
   var model=new Converter();model.Wire(window);
   window.SourceInitialized+=(s,e)=>{try{int rounded=2;DwmSetWindowAttribute(new WindowInteropHelper(window).Handle,33,ref rounded,4);}catch{}};
   window.ContentRendered+=(s,e)=>{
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
