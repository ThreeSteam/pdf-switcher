using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using Microsoft.Win32;

// The two looks share all program code. Shared by Word Redline, PDF Switcher and LitePDF: keep the copies identical.
// Every program holds both. look.txt beside the program names the one to start with; Switch changes it while the program runs.
// The Fluent look follows light or dark mode and the Windows accent color, and uses Mica. Values are the WinUI tokens of the same name (Common_themeresources_any.xaml).
public static class Look {
    static readonly string file=System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"look.txt");
    public static bool Fluent {get;private set;}
    public static bool Dark {get;private set;}
    static bool Chosen() {
        string forced=Environment.GetEnvironmentVariable("LOOK_STYLE");if(forced!=null)return forced=="win11";
        try{return System.IO.File.Exists(file)&&System.IO.File.ReadAllText(file).Trim()=="win11";}catch{return false;}
    }
    // The Fluent copy of an embedded XAML file is stored as win11.<name>.
    public static System.IO.Stream Open(string name) {return typeof(Look).Assembly.GetManifestResourceStream((Fluent?"win11.":"")+name);}
    static readonly Dictionary<string,string> tokens=new Dictionary<string,string>(),plain=new Dictionary<string,string>();
    static object Setting(string key,string name) {try{return Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\"+key,name,null);}catch{return null;}}
    static bool IsDark() {
        string forced=Environment.GetEnvironmentVariable("LOOK_MODE");if(forced!=null)return forced=="dark";
        object light=Setting(@"CurrentVersion\Themes\Personalize","AppsUseLightTheme");return light is int&&(int)light==0;
    }
    static string Accent(int slot,string fallback) {
        var all=Setting(@"CurrentVersion\Explorer\Accent","AccentPalette") as byte[];
        return all==null||all.Length<slot*4+3?fallback:string.Format("#{0:X2}{1:X2}{2:X2}",all[slot*4],all[slot*4+1],all[slot*4+2]);
    }
    static Look() {Use(Chosen());}
    static void Use(bool fluent) {
        Fluent=fluent;Dark=fluent&&IsDark();tokens.Clear();plain.Clear();if(!Fluent)return;
        foreach(var row in @"Text1|#E4000000|#FFFFFF
Text2|#9E000000|#C5FFFFFF
Text3|#72000000|#87FFFFFF
TextOff|#5C000000|#5DFFFFFF
OnAccent|#FFFFFF|#000000
OnAccentOff|#FFFFFF|#87FFFFFF
AccentOff|#37000000|#28FFFFFF
Control|#B3FFFFFF|#0FFFFFFF
ControlHover|#80F9F9F9|#15FFFFFF
ControlPress|#4DF9F9F9|#08FFFFFF
ControlOff|#4DF9F9F9|#0BFFFFFF
Input|#FFFFFF|#B31E1E1E
Alt|#06000000|#19000000
AltHover|#0F000000|#0BFFFFFF
Solid|#FFFFFF|#454545
Subtle|#09000000|#0FFFFFFF
SubtlePress|#06000000|#0AFFFFFF
Stroke|#0F000000|#12FFFFFF
StrokeEdge|#29000000|#18FFFFFF
StrokeAccentEdge|#66000000|#23000000
Strong|#72000000|#8BFFFFFF
Card|#B3FFFFFF|#0DFFFFFF
CardStroke|#0F000000|#19000000
Divider|#0F000000|#15FFFFFF
Layer|#80FFFFFF|#4C3A3A3A
LayerAlt|#B3FFFFFF|#733A3A3A
FlyoutStroke|#0F000000|#33000000
FocusOut|#E4000000|#FFFFFF
FocusIn|#B3FFFFFF|#B3000000
Smoke|#4D000000|#4D000000
Base|#F3F3F3|#202020
Second|#EEEEEE|#1C1C1C
Third|#F9F9F9|#282828
Flyout|#F9F9F9|#2C2C2C
Dialog|#FFFFFF|#2B2B2B
DialogStroke|#66757575|#66757575
Success|#0F7B0F|#6CCB5F
Caution|#9D5D00|#FCE100
Critical|#C42B1C|#FF99A4
EdgeFlip|-1|1".Replace("\r","").Split('\n')){var cell=row.Split('|');tokens[cell[0]]=cell[Dark?2:1];}
        tokens["Accent"]=Dark?Accent(1,"#4CC2FF"):Accent(4,"#0067C0");
        tokens["AccentText"]=Dark?Accent(0,"#99EBFF"):Accent(5,"#003E92");
        // Colors named in program code are those of the plain look.
        foreach(var pair in "#0071E3=Accent #1D1D1F=Text1 #6E6E73=Text2 #A1A1A6=Text3 #1F8A4C=Success #D70015=Critical #A05A00=Caution #1A000000=Divider #17000000=CardStroke #F5F5F7=Subtle #F2F5F5F7=Base #1F0071E3=Subtle".Split(' ')){var side=pair.Split('=');plain[side[0]]=tokens[side[1]];}
        tokens["Tab"]=tokens["Third"];tokens["Row"]=tokens["Card"];
    }
    // Takes a color of the plain look, or the name of a role that has no single color there.
    public static string Color(string value) {
        string found;
        if(Fluent)return plain.TryGetValue(value,out found)||tokens.TryGetValue(value,out found)?found:value;
        return value=="AccentText"?"#0071E3":value=="OnAccent"||value=="Tab"||value=="Row"||value=="Dialog"?"#FFFFFF":value;
    }
    public static SolidColorBrush Brush(string value) {return new SolidColorBrush((Color)ColorConverter.ConvertFromString(Color(value)));}
    // Fluent resources name their colors as @Token@.
    public static string Xaml(string text) {return Fluent?Regex.Replace(text,"@([A-Za-z0-9]+)@",m=>tokens[m.Groups[1].Value]):text;}
    public static string Read(string name) {using(var reader=new System.IO.StreamReader(Open(name)))return Xaml(reader.ReadToEnd());}

    [StructLayout(LayoutKind.Sequential)] struct Edge {public int left,right,top,bottom;}
    [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr window,int attribute,ref int value,int size);
    [DllImport("dwmapi.dll")] static extern int DwmExtendFrameIntoClientArea(IntPtr window,ref Edge edge);
    static int Build() {int n;return int.TryParse(Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion","CurrentBuildNumber","0") as string,out n)?n:0;}
    static bool glass;static System.Windows.Media.Color solid;
    // Title bar and window material. Mica needs Windows 11 22H2; older versions keep the solid base color set in the window.
    public static void Frame(Window window,bool tabbed) {
        var handle=new WindowInteropHelper(window).Handle;
        if(handle==IntPtr.Zero){window.SourceInitialized+=(s,e)=>Frame(window,tabbed);return;}
        try{
            var target=HwndSource.FromHwnd(handle).CompositionTarget;
            int dark=Dark?1:0;DwmSetWindowAttribute(handle,20,ref dark,4);
            if(!Fluent) {
                // The title bar takes the window color.
                int white=0xFFFFFF,standard=-1,off=1;
                if(glass){var none=new Edge();DwmExtendFrameIntoClientArea(handle,ref none);DwmSetWindowAttribute(handle,38,ref off,4);DwmSetWindowAttribute(handle,36,ref standard,4);target.BackgroundColor=solid;glass=false;}
                DwmSetWindowAttribute(handle,35,ref white,4);return;
            }
            // Let the material run through the title bar, also when Windows shows the accent color there.
            int clear=-2,ink=Dark?0xFFFFFF:0x1B1B1B;
            if(Build()<22621){var fill=Brush("Base").Color;int caption=fill.R|fill.G<<8|fill.B<<16;DwmSetWindowAttribute(handle,35,ref caption,4);DwmSetWindowAttribute(handle,36,ref ink,4);return;}
            int kind=tabbed?4:2;if(DwmSetWindowAttribute(handle,38,ref kind,4)!=0)return;
            var edge=new Edge {left=-1,right=-1,top=-1,bottom=-1};if(DwmExtendFrameIntoClientArea(handle,ref edge)!=0)return;
            DwmSetWindowAttribute(handle,35,ref clear,4);DwmSetWindowAttribute(handle,36,ref ink,4);
            if(!glass){solid=target.BackgroundColor;glass=true;}
            target.BackgroundColor=Colors.Transparent;window.Background=Brushes.Transparent;
        }catch{}
    }
    public static object Load(string name) {
        string text=Read(name);
        if(!SystemParameters.ClientAreaAnimation)text=Regex.Replace(text,"Duration=\"0:0:0\\.\\d+\"","Duration=\"0:0:0\"");
        return System.Windows.Markup.XamlReader.Parse(text);
    }
    // A picture of the page as it is now, to fade out over the new one.
    static Image Picture(Window window,FrameworkElement page) {
        if(!SystemParameters.ClientAreaAnimation||page.ActualWidth<1||page.ActualHeight<1)return null;
        double scale=VisualTreeHelper.GetDpi(window).DpiScaleX;var area=new Rect(0,0,page.ActualWidth,page.ActualHeight);
        var visual=new DrawingVisual();using(var draw=visual.RenderOpen()){draw.DrawRectangle(Fluent?Brush("Base"):window.Background,null,area);draw.DrawRectangle(new VisualBrush(page) {ViewboxUnits=BrushMappingMode.Absolute,Viewbox=area,Stretch=Stretch.Fill},null,area);}
        var bitmap=new System.Windows.Media.Imaging.RenderTargetBitmap((int)Math.Ceiling(area.Width*scale),(int)Math.Ceiling(area.Height*scale),96*scale,96*scale,PixelFormats.Pbgra32);bitmap.Render(visual);bitmap.Freeze();
        return new Image {Source=bitmap,Stretch=Stretch.Fill,IsHitTestVisible=false};
    }
    // Replaces the page inside the open window. The window itself, its events and the program state stay.
    // wire connects the new controls and restores what was selected. Returns an error if the choice could not be saved.
    public static string Switch(Window window,string name,bool tabbed,Action wire) {
        var picture=Picture(window,(FrameworkElement)window.Content);
        Use(!Fluent);
        Application.Current.Resources=(ResourceDictionary)Load("Theme.xaml");
        var fresh=(Window)Load(name);var page=(Grid)fresh.Content;fresh.Content=null;
        var resources=fresh.Resources;fresh.Resources=new ResourceDictionary();window.Resources=resources;
        System.Windows.NameScope.SetNameScope(window,System.Windows.NameScope.GetNameScope(fresh));
        foreach(var property in new[]{Control.BackgroundProperty,Control.ForegroundProperty,Control.FontFamilyProperty,Control.FontSizeProperty})window.SetValue(property,fresh.GetValue(property));
        // A window that was never shown still counts as open until it is closed.
        fresh.Close();
        window.Content=page;Frame(window,tabbed);wire();
        if(picture!=null) {
            Panel.SetZIndex(picture,1000);page.Children.Add(picture);
            var fade=new System.Windows.Media.Animation.DoubleAnimation(1,0,TimeSpan.FromMilliseconds(260));fade.Completed+=(s,e)=>page.Children.Remove(picture);
            picture.BeginAnimation(UIElement.OpacityProperty,fade);
        }
        try{System.IO.File.WriteAllText(file,Fluent?"win11":"plain");return null;}
        catch(Exception ex){return "界面已切换，但软件所在的文件夹无法写入，下次打开会恢复原来的界面。\n"+ex.Message;}
    }
}
