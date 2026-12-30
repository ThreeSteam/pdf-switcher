# Render the application's Document template into the Windows shell icon.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName PresentationFramework
[xml]$xml=[IO.File]::ReadAllText("$PSScriptRoot\MainWindow.xaml")
$logo=$xml.Window.'Window.Resources'.DataTemplate.Grid
$grid=[Windows.Markup.XamlReader]::Parse($logo.OuterXml)
$grid.Background=[Windows.Media.Brushes]::Transparent
$size=[Windows.Size]::new(40,40)
$grid.Measure($size)
$grid.Arrange([Windows.Rect]::new($size))
$grid.UpdateLayout()
$sizes=16,20,24,32,40,48,64,96,128,256
$stream=[IO.MemoryStream]::new()
$writer=[IO.BinaryWriter]::new($stream)
$writer.Write([uint16]0)
$writer.Write([uint16]1)
$writer.Write([uint16]$sizes.Count)
$offset=6+16*$sizes.Count
$caption=$grid.Children | Where-Object {$_ -is [Windows.Controls.Border]}
foreach($n in $sizes){
    # At taskbar sizes the arrow needs the full silhouette.
    $caption.Opacity=if($n -lt 24){0}else{1}
    $drawing=[Windows.Media.DrawingVisual]::new()
    $dc=$drawing.RenderOpen()
    $dc.PushTransform([Windows.Media.ScaleTransform]::new($n/40.0,$n/40.0))
    $dc.DrawRectangle([Windows.Media.VisualBrush]::new($grid),$null,[Windows.Rect]::new(0,0,40,40))
    $dc.Pop()
    $dc.Close()
    $bitmap=[Windows.Media.Imaging.RenderTargetBitmap]::new($n,$n,96,96,[Windows.Media.PixelFormats]::Pbgra32)
    $bitmap.Render($drawing)
    $encoder=[Windows.Media.Imaging.PngBitmapEncoder]::new()
    $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $png=[IO.MemoryStream]::new()
    $encoder.Save($png)
    $writer.Write([byte]($n%256))
    $writer.Write([byte]($n%256))
    $writer.Write([uint16]0)
    $writer.Write([uint16]1)
    $writer.Write([uint16]32)
    $writer.Write([uint32]$png.Length)
    $writer.Write([uint32]$offset)
    $pos=$stream.Position
    $stream.Position=$offset
    $writer.Write($png.ToArray())
    $offset=$stream.Position
    $stream.Position=$pos
    $png.Dispose()
}
[IO.File]::WriteAllBytes("$PSScriptRoot\App.ico",$stream.ToArray())
$writer.Dispose()
