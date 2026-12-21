# Measure routing (CanHandle) and OpenXML parsing (ReviewReader.Read) independently.
param(
    [string]$PluginAssembly = (Join-Path $PSScriptRoot '..\dist\QuickLook.Plugin.PatentDocxViewer\QuickLook.Plugin.PatentDocxViewer.dll'),
    [ValidateRange(1, 1000)][int]$Repeat = 11
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
[void][Reflection.Assembly]::LoadFrom("$env:LOCALAPPDATA\Programs\QuickLook\QuickLook.Common.dll")
$asm = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $PluginAssembly)))
$ns = 'QuickLook.Plugin.PatentDocxViewer'
$read = $asm.GetType("$ns.ReviewReader").GetMethod('Read', [Reflection.BindingFlags]'Public,NonPublic,Static')
$viewer = [Activator]::CreateInstance($asm.GetType("$ns.Plugin"))
$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function Get-Median([double[]]$Samples) {
    [Array]::Sort($Samples)
    $mid = [int][Math]::Floor($Samples.Length / 2)
    if ($Samples.Length % 2) { return $Samples[$mid] }
    return ($Samples[$mid - 1] + $Samples[$mid]) / 2
}

function Measure-Docx([string]$name, [string]$body, [int]$points, [hashtable]$parts = @{}) {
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
        $times = @(); $routes = @()
        $params = @($path.psobject.BaseObject, [Threading.CancellationToken]::None)
        for ($i = 0; $i -le $Repeat; $i++) {
            $timer = [Diagnostics.Stopwatch]::StartNew()
            if (!$viewer.CanHandle($path)) { throw "Route failed for $name" }
            $probe = $timer.Elapsed.TotalMilliseconds
            $timer.Restart()
            $doc = $read.Invoke($null, $params)
            try {
                $parse = $timer.Elapsed.TotalMilliseconds
                if ($doc.Points.Count -ne $points) { throw "Wrong point count for $name (got $($doc.Points.Count), expected $points)" }
                if ($i -gt 0) { $times += $parse; $routes += $probe }
            } finally { $doc.Dispose() }
        }
        '{0,-20} route {1,6:F3} ms   read {2,6:F2} ms' -f $name, (Get-Median $routes), (Get-Median $times)
    } finally { if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path } }
}

$ins = '<w:ins w:author="a"><w:r><w:t>New</w:t></w:r></w:ins>'
$del = '<w:del w:author="a"><w:r><w:delText>Old</w:delText></w:r></w:del>'
$plain = '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="21"/></w:rPr><w:t>Text</w:t></w:r></w:p>'

Measure-Docx 'short' ("$plain<w:p>$del$ins</w:p>$plain") 1
Measure-Docx 'late-3301' (($plain * 3300) + "<w:p>$ins</w:p>") 1
Measure-Docx 'replacements-3000' ('<w:p>' + (($del + $ins) * 3000) + '</w:p>') 3000

$styles = (1..200 | ForEach-Object { "<w:style w:type='paragraph' w:styleId='S$_'><w:name w:val='Style $_'/><w:rPr><w:rFonts w:ascii='SimSun'/><w:sz w:val='24'/></w:rPr></w:style>" }) -join ''
$styled = '<w:p><w:pPr><w:pStyle w:val="item"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>'
Measure-Docx 'numbered-3301' (($styled * 3300) + "<w:p>$ins</w:p>") 1 @{
    'word/styles.xml' = "<w:styles xmlns:w='$w'>$styles<w:style w:type='paragraph' w:styleId='item'><w:basedOn w:val='base'/></w:style><w:style w:type='paragraph' w:styleId='base'><w:pPr><w:numPr><w:numId w:val='1'/></w:numPr></w:pPr></w:style></w:styles>"
    'word/numbering.xml' = "<w:numbering xmlns:w='$w'><w:abstractNum w:abstractNumId='1'><w:lvl w:ilvl='0'><w:lvlText w:val='%1.'/></w:lvl></w:abstractNum><w:num w:numId='1'><w:abstractNumId w:val='1'/></w:num></w:numbering>"
}

$comments = (1..2000 | ForEach-Object { "<w:comment w:id='$_'>$plain</w:comment>" }) -join ''
Measure-Docx 'comments-2000' ("<w:p>$ins</w:p>" + ((1..2000 | ForEach-Object { "<w:p><w:commentRangeStart w:id='$_'/><w:r><w:t>Text</w:t></w:r><w:commentRangeEnd w:id='$_'/></w:p>" }) -join '')) 2001 @{
    'word/comments.xml' = "<w:comments xmlns:w='$w'>$comments</w:comments>"
}

$heavyStyles = (1..250 | ForEach-Object { "<w:style w:type='paragraph' w:styleId='H$_'><w:name w:val='Custom $_'/><w:pPr><w:spacing w:after='120' w:line='240'/></w:pPr><w:rPr><w:rFonts w:ascii='Calibri' w:eastAsia='SimSun'/><w:sz w:val='21'/><w:color w:val='333333'/></w:rPr></w:style>" }) -join ''
$latent = (1..200 | ForEach-Object { "<w:lsdException w:name='Builtin $_' w:uiPriority='99'/>" }) -join ''
$unusedNum = (1..80 | ForEach-Object { "<w:abstractNum w:abstractNumId='$_'><w:lvl w:ilvl='0'><w:lvlText w:val='%1.'/></w:lvl></w:abstractNum><w:num w:numId='$_'><w:abstractNumId w:val='$_'/></w:num>" }) -join ''
Measure-Docx 'plain-heavy-styles' ($plain * 300) 0 @{
    'word/styles.xml' = "<w:styles xmlns:w='$w'><w:latentStyles w:count='200'>$latent</w:latentStyles>$heavyStyles</w:styles>"
    'word/numbering.xml' = "<w:numbering xmlns:w='$w'>$unusedNum</w:numbering>"
}
