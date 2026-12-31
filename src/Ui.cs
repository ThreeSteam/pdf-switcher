using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Shapes;
using Path=System.Windows.Shapes.Path;

// Shared look and motion of Word Redline and PDF Switcher. Keep both copies identical.
namespace Ui {
    public static class Motion {
        // Follows the Windows "animation effects" setting.
        public static bool On {get{return SystemParameters.ClientAreaAnimation;}}
        public static object Load(string resource) {return Look.Load(resource);}
        public static DoubleAnimation To(double to,int ms,int delay=0) {
            return new DoubleAnimation(to,TimeSpan.FromMilliseconds(ms)) {BeginTime=TimeSpan.FromMilliseconds(delay),EasingFunction=new CubicEase {EasingMode=EasingMode.EaseOut}};
        }
        static void Move(IAnimatable target,DependencyProperty property,double to,int ms) {
            if(On&&ms>0){target.BeginAnimation(property,To(to,ms));return;}
            target.BeginAnimation(property,null);((DependencyObject)target).SetValue(property,to);
        }
        public static void Rise(FrameworkElement item,double distance,int delay=0) {
            if(!On)return;
            var shift=new TranslateTransform(0,distance);item.RenderTransform=shift;item.Opacity=0;
            var fade=To(1,260,delay);fade.Completed+=(s,e)=>{item.BeginAnimation(UIElement.OpacityProperty,null);item.Opacity=1;};
            item.BeginAnimation(UIElement.OpacityProperty,fade);shift.BeginAnimation(TranslateTransform.YProperty,To(0,300,delay));
        }
        public static void Height(FrameworkElement item,double to,bool animate) {
            if(double.IsNaN(item.Height))item.Height=to;
            Move(item,FrameworkElement.HeightProperty,to,animate?380:0);
        }
        // A white thumb slides behind the selected segment.
        public static void Segments(Border thumb,params RadioButton[] items) {
            var shift=new TranslateTransform();thumb.RenderTransform=shift;thumb.Width=0;
            Action<bool> place=animate=>{
                var item=items.FirstOrDefault(x=>x.IsChecked==true);if(item==null||item.ActualWidth==0)return;
                double x0=item.TranslatePoint(new Point(),(UIElement)thumb.Parent).X;
                Move(shift,TranslateTransform.XProperty,x0,animate?280:0);Move(thumb,FrameworkElement.WidthProperty,item.ActualWidth,animate?280:0);
            };
            foreach(var item in items){item.Checked+=(s,e)=>place(true);item.SizeChanged+=(s,e)=>place(false);}
            ((FrameworkElement)thumb.Parent).Loaded+=(s,e)=>place(false);
        }
    }
    public class Ring : FrameworkElement {
        public static readonly DependencyProperty ValueProperty=DependencyProperty.Register("Value",typeof(double),typeof(Ring),new PropertyMetadata(0.0,(o,e)=>{
            var ring=(Ring)o;double to=(double)e.NewValue;
            if(Motion.On&&to>ring.Shown)ring.BeginAnimation(ShownProperty,Motion.To(to,450));else{ring.BeginAnimation(ShownProperty,null);ring.Shown=to;}
        }));
        public static readonly DependencyProperty ShownProperty=DependencyProperty.Register("Shown",typeof(double),typeof(Ring),new FrameworkPropertyMetadata(0.0,FrameworkPropertyMetadataOptions.AffectsRender));
        public double Value {get{return (double)GetValue(ValueProperty);}set{SetValue(ValueProperty,value);}}
        public double Shown {get{return (double)GetValue(ShownProperty);}set{SetValue(ShownProperty,value);}}
        static Pen Line(Color color) {var pen=new Pen(new SolidColorBrush(color),2.4) {StartLineCap=PenLineCap.Round,EndLineCap=PenLineCap.Round};pen.Freeze();return pen;}
        readonly Pen Track=Line(Look.Fluent?Colors.Transparent:Color.FromArgb(40,118,118,128)),Arc=Line(Look.Brush("#0071E3").Color);
        protected override void OnRender(DrawingContext dc) {
            double r=Math.Min(ActualWidth,ActualHeight)/2-1.3;if(r<=0)return;var c=new Point(ActualWidth/2,ActualHeight/2);
            dc.DrawEllipse(null,Track,c,r,r);
            double part=Math.Max(0.04,Math.Min(0.999,Shown)),angle=part*2*Math.PI;
            var shape=new StreamGeometry();using(var g=shape.Open()){g.BeginFigure(new Point(c.X,c.Y-r),false,false);g.ArcTo(new Point(c.X+r*Math.Sin(angle),c.Y-r*Math.Cos(angle)),new Size(r,r),0,part>0.5,SweepDirection.Clockwise,true,false);}
            dc.DrawGeometry(null,Arc,shape);
        }
    }
    // A modal message that slides out from under the title bar.
    public static class Sheet {
        // Fluent: a content dialog in the middle of the window, buttons on their own strip.
        static void Fill(Window dialog,Window owner,FrameworkElement veil,string title,string text,Button yes,Button no) {
            var words=new StackPanel {Margin=new Thickness(24,24,24,24)};
            words.Children.Add(new TextBlock {Text=title,FontSize=20,FontWeight=FontWeights.SemiBold,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,0,0,12)});
            words.Children.Add(new ScrollViewer {MaxHeight=260,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,Content=new TextBlock {Text=text,TextWrapping=TextWrapping.Wrap,LineHeight=20}});
            var row=new Grid();row.ColumnDefinitions.Add(new ColumnDefinition());row.ColumnDefinitions.Add(new ColumnDefinition {Width=new GridLength(8)});row.ColumnDefinitions.Add(new ColumnDefinition());
            yes.Height=32;if(no==null)Grid.SetColumn(yes,2);else{no.Height=32;Grid.SetColumn(no,2);row.Children.Add(no);}row.Children.Add(yes);
            var all=new StackPanel();all.Children.Add(words);all.Children.Add(new Border {Background=Color("Base"),BorderBrush=Color("CardStroke"),BorderThickness=new Thickness(0,1,0,0),CornerRadius=new CornerRadius(0,0,7,7),Padding=new Thickness(24),Child=row});
            var stage=new Grid {Margin=new Thickness(32)};
            stage.Children.Add(new Border {Background=Color("Dialog"),CornerRadius=new CornerRadius(8),Effect=new System.Windows.Media.Effects.DropShadowEffect {BlurRadius=32,ShadowDepth=8,Direction=270,Opacity=0.3}});
            stage.Children.Add(new Border {Background=Color("Dialog"),BorderBrush=Color("DialogStroke"),BorderThickness=new Thickness(1),CornerRadius=new CornerRadius(8),Child=all});
            dialog.Content=new Grid {Children={stage}};dialog.FontSize=14;dialog.Width=484;
            dialog.Loaded+=(s,e)=>{
                if(veil!=null)veil.Visibility=Visibility.Visible;
                if(!Motion.On)return;
                var size=new ScaleTransform(1.05,1.05);stage.RenderTransformOrigin=new Point(0.5,0.5);stage.RenderTransform=size;size.BeginAnimation(ScaleTransform.ScaleXProperty,Motion.To(1,250));size.BeginAnimation(ScaleTransform.ScaleYProperty,Motion.To(1,250));
                stage.Opacity=0;stage.BeginAnimation(UIElement.OpacityProperty,Motion.To(1,83));
            };
            dialog.Closed+=(s,e)=>{if(veil!=null)veil.Visibility=Visibility.Collapsed;};
        }
        static Brush Color(string value) {return Look.Brush(value);}
        public static Window Create(Window owner,FrameworkElement veil,string title,string text,bool success,string ok=null,string cancel=null) {
            var dialog=new Window {Owner=owner,Title=title,Width=436,SizeToContent=SizeToContent.Height,ResizeMode=ResizeMode.NoResize,WindowStyle=WindowStyle.None,AllowsTransparency=true,ShowInTaskbar=false,
                Background=Brushes.Transparent,FontFamily=owner.FontFamily,FontSize=13,Foreground=owner.Foreground,Icon=owner.Icon,WindowStartupLocation=WindowStartupLocation.CenterOwner};
            TextOptions.SetTextFormattingMode(dialog,TextFormattingMode.Display);
            if(Look.Fluent) {
                var go=new Button {Content=ok??(success?"完成":"知道了"),IsDefault=true,IsCancel=cancel==null,Style=(Style)owner.FindResource("Primary")};go.Click+=(s,e)=>{dialog.DialogResult=true;};
                Fill(dialog,owner,veil,title,text,go,cancel==null?null:new Button {Content=cancel,IsCancel=true});return dialog;
            }
            var page=owner.Content as FrameworkElement;
            if(page!=null&&PresentationSource.FromVisual(page)!=null) {
                var corner=PresentationSource.FromVisual(page).CompositionTarget.TransformFromDevice.Transform(page.PointToScreen(new Point(page.ActualWidth/2,0)));
                dialog.WindowStartupLocation=WindowStartupLocation.Manual;dialog.Left=corner.X-218;dialog.Top=corner.Y;
            }
            var panel=new StackPanel {Margin=new Thickness(24,26,24,20)};
            var mark=new Path {Data=Geometry.Parse(success?"M 5,12.4 L 9.8,17.2 L 19,7.4":"M 12,5.500 L 12,13.500 M 12,17.800 L 12,18"),Stroke=Color(success?"#1F8A4C":"#D70015"),StrokeThickness=2.4,StrokeStartLineCap=PenLineCap.Round,StrokeEndLineCap=PenLineCap.Round,StrokeLineJoin=PenLineJoin.Round,Width=24,Height=24,HorizontalAlignment=HorizontalAlignment.Center,VerticalAlignment=VerticalAlignment.Center};
            panel.Children.Add(new Border {Width=46,Height=46,CornerRadius=new CornerRadius(23),Background=Color(success?"#E6F6EC":"#FDECEE"),Child=mark,Margin=new Thickness(0,0,0,12)});
            panel.Children.Add(new TextBlock {Text=title,FontSize=17,FontWeight=FontWeights.SemiBold,TextAlignment=TextAlignment.Center,TextWrapping=TextWrapping.Wrap});
            bool brief=text.Length<90;
            panel.Children.Add(new ScrollViewer {MaxHeight=240,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,Margin=new Thickness(0,8,0,20),Content=new TextBlock {Text=text,Foreground=Color("#6E6E73"),TextWrapping=TextWrapping.Wrap,LineHeight=21,TextAlignment=brief?TextAlignment.Center:TextAlignment.Left}});
            var row=new Grid();var yes=new Button {Content=ok??(success?"完成":"知道了"),IsDefault=true,IsCancel=cancel==null,Style=(Style)owner.FindResource("Primary"),Height=34};
            yes.Click+=(s,e)=>{dialog.DialogResult=true;};row.Children.Add(yes);
            if(cancel!=null) {
                row.ColumnDefinitions.Add(new ColumnDefinition());row.ColumnDefinitions.Add(new ColumnDefinition {Width=new GridLength(10)});row.ColumnDefinitions.Add(new ColumnDefinition());Grid.SetColumn(yes,2);
                row.Children.Add(new Button {Content=cancel,IsCancel=true,Height=34});
            }
            panel.Children.Add(row);
            var body=new Border {Background=Brushes.White,CornerRadius=new CornerRadius(0,0,16,16),Margin=new Thickness(32,0,32,40),Child=panel};
            var shade=new Border {Background=Brushes.White,CornerRadius=body.CornerRadius,Margin=body.Margin,Effect=new System.Windows.Media.Effects.DropShadowEffect {BlurRadius=30,ShadowDepth=8,Direction=270,Opacity=0.24}};
            var stage=new Grid {ClipToBounds=true};stage.Children.Add(shade);stage.Children.Add(body);dialog.Content=stage;
            dialog.Loaded+=(s,e)=>{
                if(veil!=null){veil.Visibility=Visibility.Visible;veil.BeginAnimation(UIElement.OpacityProperty,null);veil.Opacity=1;if(Motion.On)veil.BeginAnimation(UIElement.OpacityProperty,new DoubleAnimation(0,1,TimeSpan.FromMilliseconds(180)) {FillBehavior=FillBehavior.Stop});}
                if(!Motion.On)return;
                var shift=new TranslateTransform(0,-stage.ActualHeight);body.RenderTransform=shade.RenderTransform=shift;shift.BeginAnimation(TranslateTransform.YProperty,Motion.To(0,340));
                if(success){mark.StrokeDashArray=new DoubleCollection(new[]{10.0,10.0});mark.StrokeDashOffset=10;mark.BeginAnimation(Shape.StrokeDashOffsetProperty,Motion.To(0,420,180));}
            };
            dialog.Closed+=(s,e)=>{if(veil!=null)veil.Visibility=Visibility.Collapsed;};
            return dialog;
        }
        public static bool Ask(Window owner,FrameworkElement veil,string title,string text,string ok,string cancel) {return Create(owner,veil,title,text,false,ok,cancel).ShowDialog()==true;}
    }
}
