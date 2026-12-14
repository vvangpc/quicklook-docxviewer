# Measure the matcher and the reader independently. No QuickLook window or Office automation.
param(
    [string]$PluginAssembly = (Join-Path $PSScriptRoot '..\dist\QuickLook.Plugin.PatentDocxViewer\QuickLook.Plugin.PatentDocxViewer.dll'),
    [ValidateRange(1, 1000)][int]$Repeat = 11
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
[void][Reflection.Assembly]::LoadFrom("$env:LOCALAPPDATA\Programs\QuickLook\QuickLook.Common.dll")
$asm = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $PluginAssembly)))
$ns = 'QuickLook.Plugin.PatentDocxViewer'
$read = $asm.GetType("$ns.ReviewReader").GetMethod('Read',[Reflection.BindingFlags]'Public,NonPublic,Static')
$viewer = [Activator]::CreateInstance($asm.GetType("$ns.Plugin"))
$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
function Get-Median([double[]]$Samples) {
    [Array]::Sort($Samples)
    $mid = [int][Math]::Floor($Samples.Length / 2)
    if ($Samples.Length % 2) { return $Samples[$mid] }
    return ($Samples[$mid-1] + $Samples[$mid]) / 2
}

function Measure-Review([string]$name, [string]$body, [int]$points, [hashtable]$parts=@{}) {
    $path = [IO.Path]::Combine([IO.Path]::GetTempPath(), 'review-' + [guid]::NewGuid().ToString('N') + '.docx')
    try {
        $parts['word/document.xml'] = "<w:document xmlns:w='$w'><w:body>$body</w:body></w:document>"
        $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
        try {
            foreach ($key in $parts.Keys) {
                $stream = [IO.StreamWriter]::new($zip.CreateEntry($key).Open())
                try { $stream.Write($parts[$key]) } finally { $stream.Dispose() }
            }
        } finally { $zip.Dispose() }
        $times=@(); $routes=@()
        $params=@($path.psobject.BaseObject,[Threading.CancellationToken]::None)
        for ($i=0; $i -le $Repeat; $i++) {
            $timer = [Diagnostics.Stopwatch]::StartNew()
            if (!$viewer.CanHandle($path)) { throw "Route failed for $name" }
            $probe = $timer.Elapsed.TotalMilliseconds
            $timer.Restart()
            $doc = $read.Invoke($null, $params)
            try {
                $parse = $timer.Elapsed.TotalMilliseconds
                if ($doc.Points.Count -ne $points) { throw "Wrong point count for $name" }
                if ($i -gt 0) { $times += $parse; $routes += $probe }
            } finally { $doc.Dispose() }
        }
        # Hash the output once, outside the timed portion. Compare digests across builds.
        $data = foreach($p in $doc.Paragraphs) {
            $p.HeadingLevel
            foreach ($run in $p.Runs) { if ($run.Changed) { '+' }; if ($run.Commented) { '?' }; $run.Text }
        }
        $marks = foreach ($point in $doc.Points) { "$($point.Paragraph)/$($point.Run)/$($point.Kind)/$($point.Author)/$($point.Text)" }
        $hash = [Security.Cryptography.SHA256]::Create()
        try { $digest = [BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes((($data+$marks) -join '|')))).Replace('-','') }
        finally { $hash.Dispose() }
        '{0}   route {1:F2} ms   read {2:F2} ms   {3}' -f $name,(Get-Median $routes),(Get-Median $times),$digest
    } finally { if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path } }
}
$ins='<w:ins w:author="a"><w:r><w:t>New</w:t></w:r></w:ins>'
$del='<w:del w:author="a"><w:r><w:delText>Old</w:delText></w:r></w:del>'
$plain='<w:p><w:r><w:t>Text</w:t></w:r></w:p>'
Measure-Review 'short' ("$plain<w:p>$del$ins</w:p>$plain") 1
Measure-Review 'late-3301' (($plain*3300)+"<w:p>$ins</w:p>") 1
Measure-Review 'replacements-3000' ('<w:p>'+(($del+$ins)*3000)+'</w:p>') 3000
$styles = (1..200 | ForEach-Object { "<w:style w:styleId='S$_'/>" }) -join ''
$styled = '<w:p><w:pPr><w:pStyle w:val="item"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>'
Measure-Review 'numbered-3301' (($styled*3300)+"<w:p>$ins</w:p>") 1 @{
    'word/styles.xml'="<w:styles xmlns:w='$w'>$styles<w:style w:styleId='item'><w:basedOn w:val='base'/></w:style><w:style w:styleId='base'><w:pPr><w:numPr><w:numId w:val='1'/></w:numPr></w:pPr></w:style></w:styles>"
    'word/numbering.xml'="<w:numbering xmlns:w='$w'><w:abstractNum w:abstractNumId='1'><w:lvl w:ilvl='0'><w:lvlText w:val='%1.'/></w:lvl></w:abstractNum><w:num w:numId='1'><w:abstractNumId w:val='1'/></w:num></w:numbering>"
}
$comments = (1..2000 | ForEach-Object { "<w:comment w:id='$_'>$plain</w:comment>" }) -join ''
Measure-Review 'comments-2000' ("<w:p>$ins</w:p>" + ((1..2000 | ForEach-Object { "<w:p><w:commentRangeStart w:id='$_'/><w:r><w:t>Text</w:t></w:r><w:commentRangeEnd w:id='$_'/></w:p>" }) -join '')) 2001 @{
    'word/comments.xml'="<w:comments xmlns:w='$w'>$comments</w:comments>"
}
