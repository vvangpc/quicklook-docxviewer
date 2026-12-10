param([string]$PluginAssembly = (Join-Path $PSScriptRoot '..\dist\QuickLook.Plugin.PatentDocxViewer\QuickLook.Plugin.PatentDocxViewer.dll'))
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

try {
    $plain = '<w:p><w:r><w:t>1. 一种装置，其特征在于包括底座。</w:t></w:r></w:p>'
    $change = '<w:p><w:ins w:id="1"><w:r><w:t>A</w:t></w:r></w:ins></w:p>'
    $comment = "<w:comments xmlns:w='$w'><w:comment w:id='3'><w:p><w:r><w:t>A</w:t></w:r></w:p></w:comment></w:comments>"
    CheckRoute (Fixture '权利要求书.docx' @{'word/document.xml'=Doc $plain}) $false 'patent title and claim text alone use OfficeViewer'
    CheckRoute (Fixture 'settings.docx' @{'word/document.xml'=Doc $plain;'word/settings.xml'="<w:settings xmlns:w='$w'><w:trackRevisions/></w:settings>"}) $false 'tracking enabled without changes'
    CheckRoute (Fixture 'orphan.docx' @{'word/document.xml'=Doc '<w:p><w:commentReference w:id="4"/></w:p>';'word/comments.xml'=$comment}) $false 'unmatched comment and dangling reference'
    CheckRoute (Fixture 'comments.DOCX' @{'word/document.xml'=Doc '<w:p><w:r><w:commentReference w:id="3"/></w:r></w:p>';'word/comments.xml'=$comment}) $true 'anchored comment alone, uppercase extension'
    CheckRoute (Fixture 'late.docx' @{'word/document.xml'=Doc (($plain*3300)+$change)}) $true 'single change in paragraph 3301'
    CheckRoute (Fixture 'table.docx' @{'word/document.xml'=Doc '<w:tbl><w:tblPr><w:tblPrChange w:id="3"><w:tblPr/></w:tblPrChange></w:tblPr></w:tbl>'}) $true 'table formatting change'
    CheckRoute (Fixture 'note.docx' @{'word/document.xml'=Doc $plain;'word/footnotes.xml'="<w:footnotes xmlns:w='$w'><w:footnote w:id='1'>$change</w:footnote></w:footnotes>"}) $true 'footnote revision'
    CheckRoute (Fixture 'separator.docx' @{'word/document.xml'=Doc $plain;'word/footnotes.xml'="<w:footnotes xmlns:w='$w'><w:footnote w:type='separator'>$change</w:footnote></w:footnotes>"}) $false 'separator template ignored'
    $parts = @{'word/document.xml'=Doc $plain;'word/header2.xml'="<w:hdr xmlns:w='$w'>$change</w:hdr>";'word/_rels/document.xml.rels'="<Relationships xmlns='$rel'><Relationship Id='head' Type='$r/header' Target='header2.xml'/></Relationships>"}
    CheckRoute (Fixture 'unused-header.docx' $parts) $false 'unused header ignored'
    $parts['word/document.xml'] = Doc ($plain+'<w:sectPr><w:headerReference r:id="head"/></w:sectPr>')
    CheckRoute (Fixture 'header.docx' $parts) $true 'referenced header revision'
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
