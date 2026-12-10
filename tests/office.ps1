param([switch]$KeepFixtures)
$ErrorActionPreference='Stop'
Set-Location -LiteralPath (Split-Path $PSScriptRoot)
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type 'using System;using System.Runtime.InteropServices;public static class OfficePid { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hwnd,out int pid); }'
$dir=Join-Path ([IO.Path]::GetTempPath()) ('patent-office-test-'+[guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($dir)
$ql="$env:LOCALAPPDATA\Programs\QuickLook"
[void][Reflection.Assembly]::LoadFrom("$ql\QuickLook.Common.dll")
$dll=(Resolve-Path 'dist\QuickLook.Plugin.PatentDocxViewer\QuickLook.Plugin.PatentDocxViewer.dll').Path
$a=[Reflection.Assembly]::Load([IO.File]::ReadAllBytes($dll))
$ct=$a.GetType('QuickLook.Plugin.PatentDocxViewer.OfficeConversion')
function StartJobFor([string]$source){$j=[Activator]::CreateInstance($ct,@($source.psobject.BaseObject));$j.Start()}
function AssertEq($got,$expected,$label){if($got -cne $expected){throw "$label expected <$expected>, got <$got>"};Write-Output "PASS $label"}
function XmlPart($f,$part){$z=[IO.Compression.ZipFile]::OpenRead($f);try{$r=[IO.StreamReader]::new($z.GetEntry($part).Open());try{[xml]$r.ReadToEnd()}finally{$r.Dispose()}}finally{$z.Dispose()}}
function CheckOwner($handle,$name,$prior){$procId=0;[void][OfficePid]::GetWindowThreadProcessId([IntPtr]$handle,[ref]$procId);$p=Get-Process -Id $procId;if($p.ProcessName -ne $name -or $prior -contains $procId){throw 'Fixture process ownership uncertain'}}
function Stamp($f){$item=Get-Item -LiteralPath $f; ((Get-FileHash -LiteralPath $f).Hash+'|'+$item.LastWriteTimeUtc.Ticks+'|'+$item.Attributes)}
try {
    $doc=Join-Path $dir '返稿.doc';$xls=Join-Path $dir '试验数据.xls'
    $prior=@(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
    $word=New-Object -ComObject Word.Application
    $owned=$false
    try{
        if($word.Documents.Count){throw 'Fixture Word already contains documents'}
        Write-Output 'Creating a native Word fixture'
        $d=$word.Documents.Add(); CheckOwner $d.Windows.Item(1).Hwnd 'WINWORD' $prior;$owned=$true
        $word.Visible=$false;$word.DisplayAlerts=0;$word.AutomationSecurity=3
        $d.Content.Text="技术领域"+[char]13+"装置采用轴承。"+[char]13+"x+1"
        Write-Output 'Adding Word equation and review marks'
        [void]$d.OMaths.Add($d.Range($d.Content.End-4,$d.Content.End-1));[void]$d.OMaths.BuildUp()
        $eqRange=$d.Range(4,4);[void]$d.Fields.Add($eqRange,-1,'EQ \f(a,b)',$false)
        [void]$d.Comments.Add($d.Range(0,4),'核对领域')
        $range=$d.Content
        if(!$range.Find.Execute('轴承')){throw 'Missing Word fixture anchor'}
        $d.TrackRevisions=$true;$range.Text='电机';$d.TrackRevisions=$false
        Write-Output 'Saving Word 97 fixture'
        $format=0;$discard=0;$nativePath=$doc.psobject.BaseObject
        $d.SaveAs2([ref]$nativePath,[ref]$format);$d.Close([ref]$discard)
        $oldDoc=$word.Documents.Open([ref]$nativePath,[ref]$false,[ref]$true,[ref]$false)
        $sourceMath=$oldDoc.OMaths.Count;$sourceShapes=$oldDoc.InlineShapes.Count
        $oldDoc.Close([ref]$discard)
    }finally{if($owned){$discard=0;$word.Quit([ref]$discard)}}
    $prior=@(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
    $excel=New-Object -ComObject Excel.Application;$owned=$false
    try{
        CheckOwner $excel.Hwnd 'EXCEL' $prior;$owned=$true;$excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.AutomationSecurity=3
        $wb=$excel.Workbooks.Add(-4167);$s=$wb.Sheets.Item(1);$s.Name='Probe'
        $s.Range('A1').Value2='已知单元格';$s.Range('B1').Formula='=6*7'
        $t=$wb.Sheets.Add([Type]::Missing,$s);$t.Name='Result';$t.Range('A1').Formula='=Probe!B1+1'
        $s.Activate();$wb.SaveAs($xls,56);$wb.Close($false)
    }finally{if($owned){$excel.Quit()}}
    $wordBefore=Stamp $doc;$excelBefore=Stamp $xls
    $wj=StartJobFor $doc;$xj=StartJobFor $xls
    try{[Threading.Tasks.Task]::WaitAll([Threading.Tasks.Task[]]@($wj,$xj))}
    catch{foreach($t in @($wj,$xj)){if($t.IsFaulted){Write-Output $t.Exception.ToString()}};throw}
    $outDoc=$wj.Result;$outBook=$xj.Result
    AssertEq $outDoc ([IO.Path]::ChangeExtension($doc,'.docx')) 'Word published absolute path'
    AssertEq $outBook ([IO.Path]::ChangeExtension($xls,'.xlsx')) 'Excel published absolute path'
    AssertEq (Stamp $doc) $wordBefore 'Word source hash, timestamp and attributes'
    AssertEq (Stamp $xls) $excelBefore 'Excel source hash, timestamp and attributes'
    $xml=XmlPart $outDoc 'word/document.xml'
    AssertEq ($xml.DocumentElement.InnerText.Contains('技术领域')) $true 'Word body'
    AssertEq ($xml.GetElementsByTagName('oMath','*').Count) $sourceMath 'Word native equation count matches reopened DOC'
    $instructions=($xml.GetElementsByTagName('instrText','*') | ForEach-Object InnerText) -join ''
    AssertEq ($instructions.Contains('EQ \f(a,b)')) $true 'Word EQ fraction field'
    if($sourceShapes -gt 0){
        $pictures=$xml.GetElementsByTagName('blip','*').Count+$xml.GetElementsByTagName('imagedata','*').Count
        AssertEq ($pictures -ge $sourceShapes) $true 'legacy equation artwork preserved'
    }
    AssertEq ($xml.GetElementsByTagName('ins','*').Count -gt 0) $true 'Word tracked insertion'
    $comments=XmlPart $outDoc 'word/comments.xml';AssertEq ($comments.DocumentElement.InnerText.Contains('核对领域')) $true 'Word comment'
    $workbook=XmlPart $outBook 'xl/workbook.xml';AssertEq (($workbook.GetElementsByTagName('sheet','*') | ForEach-Object { $_.GetAttribute('name') }) -join ',') 'Probe,Result' 'sheet names and order'
    $sheet1=XmlPart $outBook 'xl/worksheets/sheet1.xml';$sheet2=XmlPart $outBook 'xl/worksheets/sheet2.xml'
    $strings=XmlPart $outBook 'xl/sharedStrings.xml'
    AssertEq ($strings.DocumentElement.InnerText.Contains('已知单元格')) $true 'Excel string value'
    AssertEq ($sheet1.GetElementsByTagName('f','*')[0].InnerText) '6*7' 'ordinary cell formula'
    AssertEq ($sheet2.GetElementsByTagName('f','*')[0].InnerText) 'Probe!B1+1' 'cross-sheet formula'
    AssertEq ($sheet2.GetElementsByTagName('v','*')[0].InnerText) '43' 'cached calculation'
    foreach($source in @($doc,$xls)){
        $target=$ct.GetMethod('Target').Invoke($null,@($source.psobject.BaseObject));$before=Stamp $target
        $one=StartJobFor $source;$two=StartJobFor $source
        $p1=$one.GetAwaiter().GetResult();$p2=$two.GetAwaiter().GetResult()
        AssertEq ($p1 -ne $p2) $true 'concurrent unique paths'
        AssertEq (Stamp $target) $before 'existing target preserved'
        $names=@([IO.Path]::GetFileNameWithoutExtension($p1),[IO.Path]::GetFileNameWithoutExtension($p2))
        AssertEq ($names -contains ([IO.Path]::GetFileNameWithoutExtension($source)+'_已转换 (2)')) $true 'numbered copy'
        $item=Get-Item -LiteralPath $source
        $item.IsReadOnly=$true
        try{
            $stamp=Stamp $source;$readonly=StartJobFor $source
            [void]$readonly.GetAwaiter().GetResult()
            AssertEq (Stamp $source) $stamp 'read-only source preserved'
        }finally{$item.IsReadOnly=$false}
        $job=[Activator]::CreateInstance($ct,@($source.psobject.BaseObject))
        $beforeCount=@(Get-ChildItem -LiteralPath $dir -File).Count
        $task=$job.Start();$job.Cancel()
        try{[void]$task.GetAwaiter().GetResult()}catch{}
        AssertEq $task.IsFaulted $true 'explicit cancellation'
        AssertEq @(Get-ChildItem -LiteralPath $dir -File).Count $beforeCount 'cancel leaves directory unchanged'
    }
    if($KeepFixtures){Write-Output "Fixtures: $dir"}
}finally{
    if(!$KeepFixtures -and [IO.Path]::GetFullPath($dir).StartsWith([IO.Path]::GetTempPath()) -and (Split-Path -Leaf $dir) -like 'patent-office-test-*'){Remove-Item -LiteralPath $dir -Recurse -Force}
}
