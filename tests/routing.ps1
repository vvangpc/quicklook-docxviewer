param(
    [string]$PluginAssembly = (Join-Path $PSScriptRoot '..\dist\QuickLook.Plugin.PatentDocxViewer\QuickLook.Plugin.PatentDocxViewer.dll'),
    [switch]$BenchmarkComments
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
[void][Reflection.Assembly]::LoadFrom((Join-Path $env:LOCALAPPDATA 'Programs\QuickLook\QuickLook.Common.dll'))
$asm = [Reflection.Assembly]::LoadFrom((Resolve-Path -LiteralPath $PluginAssembly))
$viewer = [Activator]::CreateInstance($asm.GetType('QuickLook.Plugin.PatentDocxViewer.Plugin', $true))
$temp = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('ql-routing-'+[Guid]::NewGuid().ToString('N')))).FullName
$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$rel = 'http://schemas.openxmlformats.org/package/2006/relationships'

function Doc([string]$body) { "<w:document xmlns:w='$w' xmlns:r='$r'><w:body>$body</w:body></w:document>" }
function Fixture([string]$name, [hashtable]$parts) {
    $path = Join-Path $temp $name
    $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
    try {
        foreach ($part in $parts.Keys) {
            $out = [IO.StreamWriter]::new($zip.CreateEntry($part).Open())
            try { $out.Write($parts[$part]) } finally { $out.Dispose() }
        }
    } finally { $zip.Dispose() }
    return $path
}
function CheckRoute([string]$path, [bool]$expected, [string]$case) {
    if ($viewer.CanHandle($path) -ne $expected) { throw "Incorrect route: $case" }
    Write-Output "PASS $case"
}

# Compare builds in separate PowerShell processes. Only time the matcher, never ZIP creation.
function Measure-CommentRoute([string]$name, [string]$anchors, [string]$comments, [bool]$expected) {
    $path = Fixture "$name.docx" @{'word/document.xml'=Doc "<w:p>$anchors</w:p>"; 'word/comments.xml'=$comments}
    $watch = [Diagnostics.Stopwatch]::new()
    $times = for ($i = 0; $i -le 11; $i++) {
        $watch.Restart()
        $actual = $viewer.CanHandle($path)
        $watch.Stop()
        if ($actual -ne $expected) { throw "Incorrect measured route: $name" }
        if ($i) { $watch.Elapsed.TotalMilliseconds }
    }
    [Array]::Sort($times)
    '{0}   route {1:F3} ms' -f $name,$times[5]
}

try {
    $plain = '<w:p><w:r><w:t>1. 一种装置，其特征在于包括底座。</w:t></w:r></w:p>'
    $change = '<w:p><w:ins w:id="1"><w:r><w:t>A</w:t></w:r></w:ins></w:p>'
    $comment = "<w:comments xmlns:w='$w'><w:comment w:id='3'><w:p><w:r><w:t>A</w:t></w:r></w:p></w:comment></w:comments>"
    CheckRoute (Fixture '权利要求书.docx' @{'word/document.xml'=Doc $plain}) $false 'patent title and claim text alone use OfficeViewer'
    CheckRoute (Fixture 'settings.docx' @{'word/document.xml'=Doc $plain;'word/settings.xml'="<w:settings xmlns:w='$w'><w:trackRevisions/></w:settings>"}) $false 'tracking enabled without changes'
    CheckRoute (Fixture 'orphan.docx' @{'word/document.xml'=Doc '<w:p><w:commentReference w:id="4"/></w:p>';'word/comments.xml'=$comment}) $false 'unmatched comment and dangling reference'
    CheckRoute (Fixture 'comments.DOCX' @{'word/document.xml'=Doc '<w:p><w:r><w:commentReference w:id="3"/></w:r></w:p>';'word/comments.xml'=$comment}) $true 'anchored comment alone, uppercase extension'
    $mixed = "<w:comments xmlns:w='$w'><w:comment w:id='1' w:author='乙'>$plain</w:comment><w:comment w:id='2' w:author='甲'>$plain</w:comment></w:comments>"
    $missing = '<w:r><w:commentReference w:id="99999"/></w:r>'
    $first = '<w:r><w:commentReference w:id="1"/></w:r>'
    $second = '<w:r><w:commentReference w:id="2"/></w:r>'
    CheckRoute (Fixture 'mixed-authors.docx' @{'word/document.xml'=Doc "<w:p>$second</w:p>";'word/comments.xml'=$mixed}) $true 'later matching ID with a different author'
    CheckRoute (Fixture 'orphan-before-hit.docx' @{'word/document.xml'=Doc "<w:p>$missing$first</w:p>";'word/comments.xml'=$mixed}) $true 'orphan before matching anchor reuses the earlier ID'
    CheckRoute (Fixture 'orphan-to-note.docx' @{'word/document.xml'=Doc "<w:p>$missing</w:p>";'word/comments.xml'=$mixed;
        'word/footnotes.xml'="<w:footnotes xmlns:w='$w'><w:footnote w:id='9'><w:p>$second</w:p></w:footnote></w:footnotes>"}) $true 'cached IDs resolve a later footnote anchor'
    CheckRoute (Fixture 'repeated-orphans.docx' @{'word/document.xml'=Doc ('<w:p>'+($missing*128)+'</w:p>');'word/comments.xml'=$mixed}) $false 'no matching ID among repeated anchors'
    CheckRoute (Fixture 'no-comments-part.docx' @{'word/document.xml'=Doc "<w:p>$missing$first$second</w:p>"}) $false 'multiple references without a comments part'
    if ($BenchmarkComments) {
        $entries = (1..5000 | ForEach-Object { "<w:comment w:id='$_' w:author='Author$($_ % 5)'>$plain</w:comment>" }) -join ''
        $many = "<w:comments xmlns:w='$w'>$entries</w:comments>"
        Measure-CommentRoute 'comments-5000-first' $first $many $true
        Measure-CommentRoute 'comments-5000-last' '<w:r><w:commentReference w:id="5000"/></w:r>' $many $true
        Measure-CommentRoute 'comments-5000-orphan-first' ($missing+$first) $many $true
        Measure-CommentRoute 'comments-5000-no-match' ($missing*128) $many $false
    }
    CheckRoute (Fixture 'late.docx' @{'word/document.xml'=Doc (($plain*3300)+$change)}) $true 'single change in paragraph 3301'
    CheckRoute (Fixture 'table.docx' @{'word/document.xml'=Doc '<w:tbl><w:tblPr><w:tblPrChange w:id="3"><w:tblPr/></w:tblPrChange></w:tblPr></w:tbl>'}) $true 'table formatting change'
    CheckRoute (Fixture 'note.docx' @{'word/document.xml'=Doc $plain;'word/footnotes.xml'="<w:footnotes xmlns:w='$w'><w:footnote w:id='1'>$change</w:footnote></w:footnotes>"}) $true 'footnote revision'
    CheckRoute (Fixture 'separator.docx' @{'word/document.xml'=Doc $plain;'word/footnotes.xml'="<w:footnotes xmlns:w='$w'><w:footnote w:type='separator'>$change</w:footnote></w:footnotes>"}) $false 'separator template ignored'
    $parts = @{'word/document.xml'=Doc $plain;'word/header2.xml'="<w:hdr xmlns:w='$w'>$change</w:hdr>";'word/_rels/document.xml.rels'="<Relationships xmlns='$rel'><Relationship Id='head' Type='$r/header' Target='header2.xml'/></Relationships>"}
    CheckRoute (Fixture 'unused-header.docx' $parts) $false 'unused header ignored'
    $parts['word/document.xml'] = Doc ($plain+'<w:sectPr><w:headerReference r:id="head"/></w:sectPr>')
    CheckRoute (Fixture 'header.docx' $parts) $true 'referenced header revision'
    $parts['word/_rels/document.xml.rels'] = "<Relationships xmlns='$rel'><Relationship Id='head' Type='$r/header' TargetMode='External' Target='header2.xml'/></Relationships>"
    CheckRoute (Fixture 'external-header.docx' $parts) $false 'external relationship is never a local header'
    CheckRoute (Fixture 'missing-body.docx' @{'word/document.xml'="<w:document xmlns:w='$w'>$change</w:document>"}) $false 'metadata outside a missing body cannot trigger review'
    CheckRoute (Fixture 'orphan-story.docx' @{'word/footnotes.xml'="<w:footnotes xmlns:w='$w'><w:footnote>$change</w:footnote></w:footnotes>"}) $false 'no main document'
    CheckRoute (Fixture '~$lock.docx' @{'word/document.xml'=Doc $change}) $false 'Word lock file ignored'
    CheckRoute (Join-Path $temp '~$convert.doc') $false 'conversion lock file ignored'
    CheckRoute (Fixture 'comment-at-end.docx' @{'word/document.xml'=Doc (($plain*2000)+'<w:p><w:commentRangeEnd w:id="3"/></w:p>');'word/comments.xml'=$comment}) $true 'comment ID resolved on demand near the end'
    $alternate = "<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'><mc:Choice Requires='other'>$change</mc:Choice><mc:Fallback>$plain</mc:Fallback></mc:AlternateContent>"
    CheckRoute (Fixture 'alternate.docx' @{'word/document.xml'=Doc $alternate}) $false 'ignore revisions only in unused compatibility branches'
    CheckRoute (Fixture 'alternate-next.docx' @{'word/document.xml'=Doc ($alternate+$change)}) $true 'probe resumes after compatibility branch'
    $damaged=Join-Path $temp 'damaged.docx'
    [IO.File]::WriteAllText($damaged,'bad ZIP')
    CheckRoute $damaged $false 'invalid DOCX does not break the matcher'
    foreach ($ext in '.doc','.xls') { CheckRoute (Join-Path $temp ('source'+$ext)) $true "conversion $ext" }
    foreach ($ext in '.xlsx','.pptx','.docm') { CheckRoute (Join-Path $temp ('source'+$ext)) $false "pass through $ext" }
} finally {
    if ([IO.Path]::GetDirectoryName($temp) -eq [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\') -and
        [IO.Path]::GetFileName($temp) -match '^ql-routing-[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $temp -Force -Recurse
    }
}
