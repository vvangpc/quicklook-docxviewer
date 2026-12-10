$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath (Split-Path $PSScriptRoot)
& .\build.ps1 -CompileOnly
Add-Type -AssemblyName System.IO.Compression.FileSystem
$ql = "$env:LOCALAPPDATA\Programs\QuickLook"
[void][Reflection.Assembly]::LoadFrom("$ql\QuickLook.Common.dll")
$dll = (Resolve-Path 'dist\QuickLook.Plugin.PatentDocxViewer\QuickLook.Plugin.PatentDocxViewer.dll').Path
$assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($dll))
$ns = 'QuickLook.Plugin.PatentDocxViewer'
$reader = $assembly.GetType("$ns.ReviewReader").GetMethod('Read',[Reflection.BindingFlags]'Public,NonPublic,Static')
$tmp = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('patent-review-test-'+[guid]::NewGuid().ToString('N')))).FullName
$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$m = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

function Check($actual,$expected,[string]$label) {
    if ($actual -cne $expected) { throw "$label expected <$expected>, got <$actual>" }
    Write-Output "PASS $label"
}
function MakeDoc([string]$name,[string]$body,[hashtable]$parts=@{}) {
    $path = Join-Path $tmp $name
    $parts['word/document.xml'] = "<w:document xmlns:w='$w' xmlns:m='$m'><w:body>$body</w:body></w:document>"
    $zip = [IO.Compression.ZipFile]::Open($path,'Create')
    try {
        foreach ($pair in $parts.GetEnumerator()) {
            $stream = [IO.StreamWriter]::new($zip.CreateEntry($pair.Key).Open())
            try { $stream.Write($pair.Value) } finally { $stream.Dispose() }
        }
    } finally { $zip.Dispose() }
    return $path
}
function Parse([string]$path) {
    $reader.Invoke($null,@($path.psobject.BaseObject,[Threading.CancellationToken]::None))
}
function VisibleText($doc) {
    ($doc.Paragraphs | ForEach-Object { ($_.Runs | ForEach-Object { $_.Text }) -join '' }) -join "`n"
}

try {
    $before = '<w:r><w:t>采用</w:t></w:r>'
    $del = '<w:del w:id="1" w:author="甲"><w:r><w:delText>旧部件</w:delText></w:r></w:del>'
    $ins = '<w:ins w:id="2" w:author="甲"><w:r><w:t>新部件</w:t></w:r></w:ins>'
    $anchor = '<w:commentRangeStart w:id="0"/><w:r><w:t>位置</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>'
    $comments = "<w:comments xmlns:w='$w'><w:comment w:id='0' w:author='乙'><w:p><w:r><w:t>请核对尺寸。</w:t></w:r></w:p></w:comment></w:comments>"
    $file = MakeDoc 'review.docx' ("<w:p>$before$del$ins$anchor</w:p><w:p>$del</w:p>") @{'word/comments.xml'=$comments}
    $stamp = (Get-FileHash -LiteralPath $file).Hash
    $doc = Parse $file
    $text = VisibleText $doc
    Check ($text.Contains('采用新部件位置')) $true 'final sentence'
    Check ($text.Contains('旧部件')) $false 'deleted text absent throughout manuscript'
    Check (@($doc.Points | Where-Object Kind -eq 'replace').Count) 1 'replacement is a single stop'
    Check (@($doc.Points | Where-Object Kind -eq 'delete').Count) 1 'standalone deletion retains its position'
    $note = @($doc.Points | Where-Object Kind -eq 'comment')
    Check $note.Count 1 'one comment, one stop'
    Check $note[0].Text '请核对尺寸。' 'comment body'
    Check $note[0].Author '乙' 'comment author'
    Check ($doc.Paragraphs[0].Runs | Where-Object { $_.Changed -and $_.Text -eq '新部件' } | Measure-Object).Count 1 'highlight new wording'
    Check ($doc.Paragraphs[0].Runs | Where-Object { $_.Commented -and $_.Text -eq '位置' } | Measure-Object).Count 1 'comment only marks its referenced text'
    Check (Get-FileHash -LiteralPath $file).Hash $stamp 'read-only source'

    $entryConstructor = $assembly.GetType("$ns.ReviewEntry").GetConstructors([Reflection.BindingFlags]'NonPublic,Instance')[0]
    $entries = for ($i = 0; $i -lt $doc.Points.Count; $i++) {
        $entryConstructor.Invoke(@($doc, $i))
    }
    Check ($entries[0].Preview) '新部件' 'sidebar replacement uses accepted wording only'
    Check ($entries[1].Preview) '请核对尺寸。' 'sidebar comment is distinguishable from a revision in the same paragraph'
    Check ($entries[2].Preview) '第 2 段 · 此处有删除' 'sidebar identifies standalone deletion without exposing removed text'

    $paragraph = '<w:p><w:r><w:t>未改。</w:t></w:r></w:p>'
    $long = Parse (MakeDoc 'late.docx' (($paragraph * 3300) + "<w:p>$ins</w:p>"))
    Check $long.Paragraphs.Count 3301 'entire long document remains readable'
    Check $long.Points.Count 1 'only stop in long document'
    Check $long.Points[0].Paragraph 3300 'first stop at end of document'

    $formula = '<m:oMath><m:f><m:num><m:r><m:t>a+b</m:t></m:r></m:num><m:den><m:r><m:t>c+d</m:t></m:r></m:den></m:f></m:oMath>'
    $row = '<w:tr><w:trPr><w:del w:id="4" w:author="甲"/></w:trPr><w:tc><w:p><w:r><w:t>已删行</w:t></w:r></w:p></w:tc></w:tr>'
    $file = MakeDoc 'table.docx' ("<w:p>$formula</w:p><w:tbl>$row</w:tbl>")
    $doc = Parse $file
    $text = VisibleText $doc
    Check ($text.Contains('(a+b)/(c+d)')) $true 'equation preserves grouping'
    Check ($text.Contains('已删行')) $false 'deleted table row text absent'
    Check (@($doc.Points | Where-Object Kind -eq 'delete').Count -gt 0) $true 'removed row has a navigation stop'

    $cell = "<w:del><w:p><w:r><w:t>旧段落</w:t></w:r></w:p></w:del><w:ins><w:p>$before</w:p></w:ins>"
    $inner = '<w:tr><w:trPr><w:del/></w:trPr><w:tc><w:p><w:r><w:t>旧内表</w:t></w:r><w:commentRangeEnd w:id="0"/></w:p></w:tc></w:tr>'
    $rowProps = '<w:tblPrEx><w:tblPrExChange w:author="乙"><w:tblPrEx/></w:tblPrExChange></w:tblPrEx>'
    $fraction = $formula.Replace('<m:r><m:t>a+b</m:t></m:r>', '<w:del><m:r><m:t>旧分子</m:t></m:r></w:del><w:ins><m:r><m:t>新分子</m:t></m:r></w:ins>')
    $file = MakeDoc 'nested.docx' ("<w:tbl><w:tr>$rowProps<w:tc>$cell<w:tbl>$inner</w:tbl></w:tc></w:tr></w:tbl><w:p>$fraction</w:p>") @{'word/comments.xml'=$comments}
    $doc = Parse $file
    $text = VisibleText $doc
    Check ($text -match '旧段落|旧内表|旧分子') $false 'deleted nested blocks and math never show past wording'
    Check ($text.Contains('(新分子)/(c+d)')) $true 'edited numerator keeps fraction semantics'
    Check (@($doc.Points | Where-Object Kind -eq 'format').Count) 1 'tracked row table-property exception'
    Check (@($doc.Points | Where-Object Kind -eq 'comment').Count) 1 'end-only comment anchor in removed nested row'
    foreach ($point in $doc.Points) {
        if ($point.Run -lt 0 -or $point.Run -ge $doc.Paragraphs[$point.Paragraph].Runs.Count) { throw 'Invalid nested review anchor' }
    }

    $drawing = '<w:p><w:r><w:drawing><blip xmlns="urn:test-image" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="photo"/></w:drawing></w:r></w:p>'
    $mediaParts = @{'word/_rels/document.xml.rels'='<Relationships><Relationship Id="photo" Target="media/photo.png"/></Relationships>'; 'word/media/photo.png'='original image bytes'}
    $file = MakeDoc 'images.docx' $drawing $mediaParts
    $doc = Parse $file
    try {
        $image = $doc.Paragraphs[0].Runs[0].Source
        Check ([Text.Encoding]::UTF8.GetString($image.Read()).Contains('original image bytes')) $true 'read original media on demand'
        $writer = [IO.File]::Open($file,'Open','Write',([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
        $writer.Dispose()
        $mediaParts['word/media/photo.png'] = 'replacement document'
        $replacement = MakeDoc 'replacement.docx' $drawing $mediaParts
        [IO.File]::SetLastWriteTimeUtc($replacement,[DateTime]::UtcNow.AddMinutes(-5))
        [IO.File]::Replace($replacement,$file,[System.Management.Automation.Language.NullString]::Value)
        Check ($null -eq $image.Read()) $true 'changed path never supplies a different document image'
    } finally { $doc.Dispose() }
    Check ($null -eq $image.Read()) $true 'released manuscript stops loading images'

    $validate = $assembly.GetType("$ns.StorageInfo").GetMethod('ValidateLegacyContainer',[Reflection.BindingFlags]'Static,NonPublic')
    foreach ($ext in '.doc','.xls') {
        $broken = Join-Path $tmp ('truncated'+$ext)
        [IO.File]::WriteAllBytes($broken,[byte[]](208,207,17,224,161,177,26,225))
        $failure = $null
        try { $validate.Invoke($null,@($broken.psobject.BaseObject,($ext -eq '.doc'))) } catch { $failure=$_.Exception.GetBaseException() }
        Check ($failure -is [IO.InvalidDataException]) $true "reject truncated $ext before Office import"
    }
} finally {
    if ([IO.Path]::GetDirectoryName($tmp) -eq [IO.Path]::GetTempPath().TrimEnd('\') -and [IO.Path]::GetFileName($tmp) -match '^patent-review-test-[0-9a-f]{32}$') {
        Remove-Item -LiteralPath $tmp -Force -Recurse
    }
}
