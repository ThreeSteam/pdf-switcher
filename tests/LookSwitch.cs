using System;using System.IO;using System.Linq;using System.Windows;using System.Windows.Controls;using System.Windows.Threading;using System.Windows.Media;using System.Windows.Media.Imaging;
public static class T {
 static void Log(object s){File.AppendAllText("log.txt",s+"\n");}
 static void Wait(int ms){var f=new DispatcherFrame();var t=new DispatcherTimer(DispatcherPriority.Background){Interval=TimeSpan.FromMilliseconds(ms)};t.Tick+=(s,e)=>{t.Stop();f.Continue=false;};t.Start();Dispatcher.PushFrame(f);}
 static void Shot(Window w,string f){var c=(FrameworkElement)w.Content;var b=new RenderTargetBitmap((int)c.ActualWidth,(int)c.ActualHeight,96,96,PixelFormats.Pbgra32);b.Render(c);var p=new PngBitmapEncoder();p.Frames.Add(BitmapFrame.Create(b));using(var s=File.Create(f))p.Save(s);}
 static string D(Converter m,Window w){var g=(DataGrid)w.FindName("FilesGrid");Func<string,bool?> r=n=>((RadioButton)w.FindName(n)).IsChecked;
  return string.Join("\n",m.Files.Select(p=>p.Name+"|"+p.Kind+"|"+p.Status+"|"+p.Output+"|"+p.Actual))+"\nrows="+string.Join(",",g.SelectedItems.Cast<FileRow>().Select(f=>f.Name))+" mode="+r("Follow")+r("Clean")+r("Markup")+" conflict="+((ComboBox)w.FindName("Conflict")).SelectedIndex+" open="+m.CanOpen+" msg="+m.Message;}
 [STAThread] public static int Main(string[] a){try{
  var app=new Application();app.Resources=(ResourceDictionary)Ui.Motion.Load("Theme.xaml");var w=(Window)Ui.Motion.Load("MainWindow.xaml");Look.Frame(w,false);var m=new Converter();m.Wire(w);
  bool once=false;w.ContentRendered+=(s,e)=>{if(once)return;once=true;try{
   m.Add(Directory.GetFiles(a[0]+"\\new","*.docx").Take(7));Log("added");Wait(900);Log("waited");m.Files[1].Set("转换失败","error");((RadioButton)w.FindName("Clean")).IsChecked=true;((ComboBox)w.FindName("Conflict")).SelectedIndex=2;var g=(DataGrid)w.FindName("FilesGrid");g.SelectedItems.Clear();g.SelectedItems.Add(m.Files[2]);g.SelectedItems.Add(m.Files[4]);m.Message="测试";Wait(300);
   string before=D(m,w);Log(before+"\n");
   for(int i=0;i<7;i++){var t=System.Diagnostics.Stopwatch.StartNew();((Button)w.FindName("LookSwitch")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));long ms=t.ElapsedMilliseconds;Wait(600);string now=D(m,w);Log("switch "+i+" fluent="+Look.Fluent+" "+ms+"ms same="+(now==before)+" windows="+app.Windows.Count+" children="+((Grid)w.Content).Children.Count+"\n"+(now==before?"":now+"\n"));}
   GC.Collect();GC.WaitForPendingFinalizers();GC.Collect();long m0=GC.GetTotalMemory(true);for(int i=0;i<20;i++){((Button)w.FindName("LookSwitch")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Wait(320);}GC.Collect();GC.WaitForPendingFinalizers();GC.Collect();Log("heap "+m0/1024+" -> "+GC.GetTotalMemory(true)/1024+" KB after 20 more, same="+(D(m,w)==before)+"\n");
   ((Button)w.FindName("Clear")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Log("cleared "+m.Files.Count+"\n");
  }catch(Exception x){Log(x);}w.Close();};
  app.Run(w);File.AppendAllText("log.txt","exited\n");return 0;}catch(Exception x){File.WriteAllText("log.txt",x.ToString());return 1;}}
}
