param([Parameter(Mandatory=$true)][string]$JobFile)
$ErrorActionPreference = 'Stop'
$word = $doc = $wordProcess = $null
$ownerFile=$JobFile+'.owner'
function HasRevisions($Doc,[string]$Path) {
    # Document.Revisions covers the main text only. Headers, footers, notes and text boxes are separate stories.
    foreach ($story in $Doc.StoryRanges) {
        $range=$story
        while ($null -ne $range) {if ([int]$range.Revisions.Count -gt 0) {return $true}; $range=$range.NextStoryRange}
    }
    # Second check in the file itself, including text boxes inside headers.
    $pattern='<w:(ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|numberingChange|\w+PrChange|\w+PrExChange|tblGridChange)[\s>/]'
    if ([IO.Path]::GetExtension($Path) -eq '.doc') {return [regex]::IsMatch([string]$Doc.WordOpenXML,$pattern)}
    Add-Type -AssemblyName System.IO.Compression
    $file=New-Object IO.FileStream($Path,[IO.FileMode]::Open,[IO.FileAccess]::Read,([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
    try {
        $zip=New-Object IO.Compression.ZipArchive($file,[IO.Compression.ZipArchiveMode]::Read)
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName -notmatch '^word/(document|header|footer|footnotes|endnotes)[^/]*\.xml$') {continue}
            $reader=New-Object IO.StreamReader($entry.Open(),[Text.Encoding]::UTF8)
            try {if ([regex]::IsMatch($reader.ReadToEnd(),$pattern)) {return $true}} finally {$reader.Dispose()}
        }
    } catch {} finally {$file.Dispose()}
    return $false
}
try {
while ($true) {
$doc=$view=$null
$tempOutput = $built = $null
$result = @{Success=$false; Skipped=$false; Error=''; Output=''; Mode=''}
function Phase([string]$Text) {
    $json = @{ Phase=$Text; At=[DateTimeOffset]::Now.ToString('o') } | ConvertTo-Json
    $file = $JobFile + '.phase'
    # Publish atomically: the UI polls this file and must never see it half written.
    for ($try=0; $try -lt 40; $try++) {
        try {
            [IO.File]::WriteAllText($file + '.tmp', $json, [Text.Encoding]::UTF8)
            if ([IO.File]::Exists($file)) { [IO.File]::Replace($file + '.tmp', $file, [NullString]::Value) } else { [IO.File]::Move($file + '.tmp', $file) }
            return
        } catch { Start-Sleep -Milliseconds 25 }
    }
}
try {
    $job = Get-Content -LiteralPath $JobFile -Raw -Encoding UTF8 | ConvertFrom-Json
    $source = [IO.Path]::GetFullPath([string]$job.Source)
    if (!(Test-Path -LiteralPath $source -PathType Leaf) -or [IO.Path]::GetExtension($source).ToLowerInvariant() -notin @('.doc','.docx','.docm')) { throw '文件不存在或不是支持的 Word 格式。' }
    $target = [IO.Path]::ChangeExtension($source,'.pdf')
    $result.Output = $target
    if ([IO.File]::Exists($target) -and !$job.Overwrite -and !$job.Numbered) {
        $result.Skipped=$true
    } else {
        $tempOutput = [IO.Path]::Combine([IO.Path]::GetDirectoryName($target),('~ps-'+[guid]::NewGuid().ToString('N').Substring(0,8)+'.pdf'))
        # Recorded so the UI can delete it after a forced stop.
        [IO.File]::WriteAllText($JobFile+'.temp',$tempOutput)
        # Verify destination permissions before starting Word.
        $probe=[IO.File]::Create($tempOutput); $probe.Dispose(); [IO.File]::Delete($tempOutput)
        if (!$word) {
        Phase '启动 Word'
        . "$PSScriptRoot\WordNative.ps1"
        $wordExe=$null
        foreach ($key in @('Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE','Registry::HKEY_CURRENT_USER\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE','Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE')) {
            $entry=Get-ItemProperty -LiteralPath $key -ErrorAction SilentlyContinue
            if ($entry -and $entry.'(default)') { $wordExe=$entry.'(default)'; break }
        }
        if (!$wordExe -or !(Test-Path -LiteralPath $wordExe)) { throw '未找到 Microsoft Word 桌面版，请先安装并完成首次启动。' }
        $wordProcess=Start-Process -FilePath $wordExe -ArgumentList '/x','/a','/w' -WindowStyle Hidden -PassThru
        @{Id=$wordProcess.Id; Ticks=$wordProcess.StartTime.Ticks} | ConvertTo-Json | Set-Content -LiteralPath $ownerFile -Encoding UTF8
        for ($i=0; $i -lt 80; $i++) {
            if ($wordProcess.HasExited) { throw 'Word 提前退出，请检查安装和激活状态。' }
            $handle=[WordNativeObject]::FindMainWindow($wordProcess.Id)
            if ($handle -ne [IntPtr]::Zero) {
                try { $native=[WordNativeObject]::FromMainWindow($handle); if ($native) {$word=$native.Application; break} } catch {}
            }
            Start-Sleep -Milliseconds 500
        }
        if (!$word) {throw 'Word 启动超时。'}
        $word.Visible=$false; $word.DisplayAlerts=0; $word.AutomationSecurity=3
        $oldLinks=$word.Options.UpdateLinksAtOpen; $word.Options.UpdateLinksAtOpen=$false
        }
        $result.WordId=$wordProcess.Id
        Phase '读取文档'
        # A deliberately incorrect password prevents a password prompt from blocking automation.
        $doc=$word.Documents.Open([string]$source,$false,$true,$false,'PDF-Switcher-no-password')
        $view=$doc.ActiveWindow.View
        $markup=[bool]$view.ShowRevisionsAndComments -and ((([bool]$view.ShowInsertionsAndDeletions -or [bool]$view.ShowFormatChanges) -and (HasRevisions $doc $source)) -or ([int]$doc.Comments.Count -gt 0 -and [bool]$view.ShowComments))
        if ($job.Review -eq 'clean') {$markup=$false}
        # Apply the reported settings again: a document saved with hidden revisions reports them as shown, but exports without marks.
        if ($markup) {foreach ($name in 'ShowRevisionsAndComments','ShowInsertionsAndDeletions','ShowFormatChanges','ShowComments') {$view.$name=[bool]$view.$name}}
        if ($job.Review -eq 'markup') {
            $markup=$true; $view.ShowRevisionsAndComments=$true
            $view.ShowInsertionsAndDeletions=$true; $view.ShowFormatChanges=$true; $view.ShowComments=$true
        }
        if (!$markup) {
            # A document saved in the Original view would otherwise export its text before the revisions.
            try {$view.RevisionsFilter.View=0; $view.RevisionsFilter.Markup=0} catch {$view.RevisionsView=0; $view.ShowRevisionsAndComments=$false}
        }
        $doc.PrintRevisions=$markup
        $item=[int]0
        if ($markup) {$item=[int]7; $result.Mode='含修订标记'} else {$result.Mode='清洁版'}
        Phase ('导出 PDF · '+$result.Mode)
        # Word keeps its own working files beside its output, so it writes to the job folder; a stopped export leaves nothing next to the document.
        $built=$JobFile+'.pdf'
        $doc.ExportAsFixedFormat([string]$built,[int]17,$false,[int]0,[int]0,[int]1,[int]1,$item)
        $stream=[IO.File]::OpenRead($built)
        try {$header=New-Object byte[] 5; [void]$stream.Read($header,0,5); if ([Text.Encoding]::ASCII.GetString($header) -ne '%PDF-') {throw 'Word 未生成有效的 PDF。'}} finally {$stream.Dispose()}
        Phase '保存结果'
        [IO.File]::Copy($built,$tempOutput)
        if ($job.Numbered) {
            $n=2
            while ([IO.File]::Exists($target)) {
                $target=[IO.Path]::Combine([IO.Path]::GetDirectoryName($source),[IO.Path]::GetFileNameWithoutExtension($source))+" ($n).pdf"
                $n++
            }
            $result.Output=$target
        }
        if ([IO.File]::Exists($target)) {
            if (!$job.Overwrite) {$result.Skipped=$true}
            else { [IO.File]::Replace($tempOutput,$target,[NullString]::Value); $tempOutput=$null; $result.Success=$true }
        } else { [IO.File]::Move($tempOutput,$target); $tempOutput=$null; $result.Success=$true }
    }
} catch { $result.Error=$_.Exception.Message }
finally {
    if ($doc) {try {$doc.Close(0)} catch {}; try {[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc)} catch {}}
    if ($tempOutput -and [IO.File]::Exists($tempOutput)) {try {[IO.File]::Delete($tempOutput)} catch {}}
    if ($built) {try {[IO.File]::Delete($built)} catch {}}
}
if ($result.Error -or !$job.More) {break}
$result | ConvertTo-Json | Set-Content -LiteralPath ($JobFile+'.partial') -Encoding UTF8
[IO.File]::Move($JobFile+'.partial',$JobFile+'.ready')
$wait=[Diagnostics.Stopwatch]::StartNew()
while (![IO.File]::Exists($JobFile+'.next')) {
    if ($wait.Elapsed.TotalSeconds -gt 60) {return}
    Start-Sleep -Milliseconds 60
}
$JobFile=[IO.File]::ReadAllText($JobFile+'.next')
if (!$JobFile) {return}
}
} finally {
    if ($word) {
        try {if ($null -ne $oldLinks) {$word.Options.UpdateLinksAtOpen=$oldLinks}} catch {}
        try {$word.NormalTemplate.Saved=$true; $word.Quit(0)} catch {}
        try {[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)} catch {}
    }
    if ($wordProcess) {try {if (!$wordProcess.WaitForExit(3000)) {$wordProcess.Kill()}} catch {}; $wordProcess.Dispose()}
    if ($tempOutput -and [IO.File]::Exists($tempOutput)) {try {[IO.File]::Delete($tempOutput)} catch {}}
    if ($JobFile -and ![IO.File]::Exists($JobFile+'.ready')) {$result | ConvertTo-Json | Set-Content -LiteralPath ($JobFile+'.result') -Encoding UTF8}
}
