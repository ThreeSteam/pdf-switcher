# Switches the look many times while files, selection and options are set, and compares the state before and after.
# Opens a test window for about half a minute. Exit code 1 and a list of differences if anything was lost.
$ErrorActionPreference='Stop'
$src=Join-Path (Split-Path $PSScriptRoot) 'src'
$dir=Join-Path $env:TEMP ('look-switch-'+[guid]::NewGuid().ToString('N'));[void][IO.Directory]::CreateDirectory($dir)
$f="$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319"
$refs='/r:System.Xaml.dll',"/r:$f\WPF\PresentationFramework.dll","/r:$f\WPF\PresentationCore.dll","/r:$f\WPF\WindowsBase.dll"
try {
foreach($style in 'plain','win11'){
  $env:LOOK_STYLE=$style;$work=Join-Path $dir $style;[void][IO.Directory]::CreateDirectory($work);Push-Location $work
  try {
    foreach($k in 'old','new'){[void][IO.Directory]::CreateDirectory("$work\$k");foreach($n in 1..8){[IO.File]::WriteAllText("$work\$k\文件$n.docx",'')}}
    & "$f\csc.exe" /nologo /target:winexe /main:T "/out:$work\PDF Switcher.exe" /r:System.Web.Extensions.dll @refs "/resource:$src\App.ico,App.ico" "/resource:$src\MainWindow.xaml,MainWindow.xaml" "/resource:$src\Theme.xaml,Theme.xaml" "/resource:$src\win11\MainWindow.xaml,win11.MainWindow.xaml" "/resource:$src\win11\Theme.xaml,win11.Theme.xaml" "$src\App.cs" "$src\Ui.cs" "$src\Look.cs" "$PSScriptRoot\LookSwitch.cs"
    if($LASTEXITCODE -ne 0){throw 'Build failed'}
    $p=Start-Process "$work\PDF Switcher.exe" -ArgumentList "`"$work`"" -WorkingDirectory $work -PassThru;$null=$p.Handle
    if(!$p.WaitForExit(90000)){$p.Kill();throw "$style : timeout"}
    $log=[IO.File]::ReadAllText("$work\log.txt")
    $bad=[regex]::Matches($log,'same=False|Exception|EXC ').Count;$good=[regex]::Matches($log,'same=True').Count
    if($bad -or !$good -or $log -notmatch 'exited'){Write-Output $log;throw "$style : $bad differences, $good equal"}
    Write-Output "PASS $style : $good switches keep the state"
  } finally {Pop-Location}
}
} finally {Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue;Remove-Item Env:LOOK_STYLE -ErrorAction SilentlyContinue}
