$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath (Split-Path $PSScriptRoot)
& .\build.ps1 -CompileOnly
Add-Type -AssemblyName System.IO.Compression.FileSystem
$ql = "$env:LOCALAPPDATA\Programs\QuickLook"
[void][Reflection.Assembly]::LoadFrom("$ql\QuickLook.Common.dll")
$dll = (Resolve-Path 'dist\QuickLook.Plugin.PatentDocxViewer\QuickLook.Plugin.PatentDocxViewer.dll').Path
$assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($dll))
$ns = 'QuickLook.Plugin.PatentDocxViewer'
$plugin = [Activator]::CreateInstance($assembly.GetType("$ns.Plugin", $true))
$reader = $assembly.GetType("$ns.ReviewReader").GetMethod('Read', [Reflection.BindingFlags]'Public,NonPublic,Static')
$reviewText = $assembly.GetType("$ns.ReviewText")
$entryCtor = $assembly.GetType("$ns.ReviewEntry").GetConstructors([Reflection.BindingFlags]'NonPublic,Instance')[0]
$converterType = $assembly.GetType("$ns.OfficeConverter", $true)

$tmp = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ('patent-core-test-' + [guid]::NewGuid().ToString('N')))).FullName
$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$m = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
$r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function Check($actual, $expected, [string]$label) {
    if ($actual -cne $expected) { throw "$label expected <$expected>, got <$actual>" }
    Write-Output "PASS $label"
}

function MakeDoc([string]$name, [string]$body, [hashtable]$parts = @{}) {
    $path = Join-Path $tmp $name
    $parts['word/document.xml'] = "<w:document xmlns:w='$w' xmlns:m='$m' xmlns:r='$r'><w:body>$body</w:body></w:document>"
    $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
    try {
        foreach ($pair in $parts.GetEnumerator()) {
            $stream = [IO.StreamWriter]::new($zip.CreateEntry($pair.Key).Open())
            try { $stream.Write($pair.Value) } finally { $stream.Dispose() }
        }
    } finally { $zip.Dispose() }
    return $path
}

function Parse([string]$path) {
    $reader.Invoke($null, @($path.psobject.BaseObject, [Threading.CancellationToken]::None))
}

function VisibleText($doc) {
    ($doc.Paragraphs | ForEach-Object { ($_.Runs | ForEach-Object { $_.Text }) -join '' }) -join "`n"
}

try {
    # 1. O(1) routing checks: all DOCX + DOC/XLS handled; lock files, folders, non-existent and other Office formats rejected.
    $plainDoc = MakeDoc '普通文档.docx' '<w:p><w:r><w:t>纯文本正文。</w:t></w:r></w:p>'
    $lockDoc = MakeDoc '~$锁文件.docx' '<w:p><w:r><w:t>锁</w:t></w:r></w:p>'
    $docFile = Join-Path $tmp '旧版.doc'; [IO.File]::WriteAllBytes($docFile, [byte[]]@(1))
    $xlsFile = Join-Path $tmp '旧表.xls'; [IO.File]::WriteAllBytes($xlsFile, [byte[]]@(1))
    $xlsxFile = Join-Path $tmp '新表.xlsx'; [IO.File]::WriteAllBytes($xlsxFile, [byte[]]@(1))
    $dirLikeDocx = Join-Path $tmp '假目录.docx'; [void][IO.Directory]::CreateDirectory($dirLikeDocx)

    Check ($plugin.CanHandle($plainDoc)) $true 'plain DOCX handled directly'
    Check ($plugin.CanHandle($docFile)) $true 'legacy DOC handled'
    Check ($plugin.CanHandle($xlsFile)) $true 'legacy XLS handled'
    Check ($plugin.CanHandle($lockDoc)) $false 'Word lock file ignored'
    Check ($plugin.CanHandle($dirLikeDocx)) $false 'directory ending in .docx ignored'
    Check ($plugin.CanHandle((Join-Path $tmp 'missing.docx'))) $false 'non-existent DOCX ignored'
    Check ($plugin.CanHandle($xlsxFile)) $false 'XLSX passed through'

    # 2. Core review parsing: replacement, deletion, comment, hover & summary.
    $before = '<w:r><w:t>采用</w:t></w:r>'
    $del = '<w:del w:id="1" w:author="甲"><w:r><w:delText>旧部件</w:delText></w:r></w:del>'
    $ins = '<w:ins w:id="2" w:author="甲"><w:r><w:t>新部件</w:t></w:r></w:ins>'
    $anchor = '<w:commentRangeStart w:id="0"/><w:r><w:t>位置</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>'
    $comments = "<w:comments xmlns:w='$w'><w:comment w:id='0' w:author='乙'><w:p><w:r><w:t>请核对尺寸。</w:t></w:r></w:p></w:comment></w:comments>"
    $file = MakeDoc 'review.docx' ("<w:p>$before$del$ins$anchor</w:p><w:p>$del</w:p>") @{'word/comments.xml' = $comments}
    $doc = Parse $file
    Check ((VisibleText $doc).Contains('采用新部件位置')) $true 'accepted body text'
    Check ((VisibleText $doc).Contains('旧部件')) $false 'deleted text excluded from body'
    Check (($doc.Points | ForEach-Object Kind) -join ',') 'replace,comment,delete' 'replacement, comment and deletion order'
    Check $doc.Points[0].Before '旧部件' 'replacement preserves before text'
    Check ($entryCtor.Invoke(@($doc, 0)).Preview) '新部件' 'sidebar replacement preview'
    Check ($entryCtor.Invoke(@($doc, 2)).Preview) '第 2 段 · 此处有删除' 'sidebar deletion preview'

    # 2b. Coalesce fragmented IME insertions, consecutive deletions, and multi-chunk replacements without merging across authors or plain text.
    $rangeMethod = $reviewText.GetMethod('Range', [Reflection.BindingFlags]'NonPublic,Static')
    $imeIns = '<w:ins w:author="甲"><w:r><w:t>（</w:t></w:r></w:ins>' +
        '<w:bookmarkStart w:id="9" w:name="_GoBack"/>' +
        '<w:ins w:author="甲"><w:r><w:t>位移</w:t></w:r></w:ins>' +
        '<w:proofErr w:type="gramStart"/>' +
        '<w:commentRangeStart w:id="0"/><w:ins w:author="甲"><w:r><w:t>传感器</w:t></w:r></w:ins><w:commentRangeEnd w:id="0"/>' +
        '<w:ins w:author="甲"><w:r><w:t>）</w:t></w:r></w:ins>'
    $multiReplace = '<w:del w:author="甲"><w:r><w:delText>旧甲</w:delText></w:r></w:del>' +
        '<w:proofErr w:type="spellStart"/>' +
        '<w:del w:author="甲"><w:r><w:delText>旧乙</w:delText></w:r></w:del>' +
        '<w:ins w:author="甲"><w:r><w:t>新甲</w:t></w:r></w:ins>' +
        '<w:ins w:author="甲"><w:r><w:t>新乙</w:t></w:r></w:ins>'
    $separate = '<w:ins w:author="甲"><w:r><w:t>甲改</w:t></w:r></w:ins><w:ins w:author="乙"><w:r><w:t>乙改</w:t></w:r></w:ins>' +
        '<w:r><w:t>，</w:t></w:r><w:ins w:author="乙"><w:r><w:t>乙续</w:t></w:r></w:ins>'
    $doc = Parse (MakeDoc 'coalesce.docx' "<w:p>$before$imeIns</w:p><w:p>$multiReplace</w:p><w:p>$separate</w:p>" @{'word/comments.xml' = $comments})
    Check (($doc.Points | ForEach-Object Kind) -join ',') 'insert,comment,replace,insert,insert,insert' 'fragmented IME edits coalesced and boundaries preserved'
    Check ($rangeMethod.Invoke($null, @($doc, $doc.Points[0], [int]200))) '（位移传感器）' 'merged IME insertion preserves full contiguous text'
    Check $doc.Points[2].Before '旧甲旧乙' 'consecutive deletions merged into single replacement Before'
    Check ($entryCtor.Invoke(@($doc, 2)).Preview) '新甲新乙' 'replacement absorbs trailing same-author IME insertions'

    # 3. Streaming styles.xml + lazy numbering.xml + cycle safety + overrides.
    $styles = "<w:styles xmlns:w='$w'>
        <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val='21'/></w:rPr></w:rPrDefault></w:docDefaults>
        <w:latentStyles w:count='100'><w:lsdException w:name='Normal'/></w:latentStyles>
        <w:style w:type='paragraph' w:styleId='item'><w:basedOn w:val='base'/></w:style>
        <w:style w:type='paragraph' w:styleId='base'><w:basedOn w:val='item'/><w:pPr><w:outlineLvl w:val='1'/><w:numPr><w:numId w:val='1'/></w:numPr></w:pPr></w:style>
        <w:style w:type='paragraph' w:styleId='item'><w:pPr><w:outlineLvl w:val='0'/></w:pPr></w:style>
    </w:styles>"
    $numbering = "<w:numbering xmlns:w='$w'>
        <w:abstractNum w:abstractNumId='8'>
            <w:lvl w:ilvl='0'><w:start w:val='1'/><w:lvlText w:val='%1.'/></w:lvl>
            <w:lvl w:ilvl='1'><w:numFmt w:val='lowerLetter'/><w:lvlText w:val='%1.%2'/></w:lvl>
        </w:abstractNum>
        <w:num w:numId='1'><w:abstractNumId w:val='8'/><w:lvlOverride w:ilvl='0'><w:startOverride w:val='5'/></w:lvlOverride></w:num>
        <w:num w:numId='2'><w:abstractNumId w:val='8'/></w:num>
    </w:numbering>"
    $style = "<w:pStyle w:val='item'/>"
    $item = "<w:p><w:pPr>$style</w:pPr>$before</w:p>"
    $second = "<w:p><w:pPr>$style<w:numPr><w:numId w:val='2'/></w:numPr></w:pPr>$before</w:p>"
    $disabled = $second.Replace("w:val='2'", "w:val='0'")
    $sub = "<w:p><w:pPr>$style<w:numPr><w:ilvl w:val='1'/></w:numPr></w:pPr>$before</w:p>"
    $removed = "<w:p><w:pPr>$style<w:rPr><w:del/></w:rPr></w:pPr>$del</w:p>"
    $doc = Parse (MakeDoc 'numbering.docx' "$item$sub$sub$disabled$second$removed$item$sub" @{'word/styles.xml' = $styles; 'word/numbering.xml' = $numbering})
    Check (VisibleText $doc) "5. 采用`n5.a 采用`n5.b 采用`n采用`n1. 采用`n`n6. 采用`n6.a 采用" 'streamed styles and lazy numbering counters'
    Check $doc.Paragraphs[0].HeadingLevel 2 'cyclic basedOn terminates and uses first matching style'

    # 4. OMML formula revisions, tables, comment threads & header/footnote stories.
    $formula = '<m:oMath><m:f><m:num><m:r><m:t>a+b</m:t></m:r></m:num><m:den><w:del><m:r><w:delText>旧分母</w:delText></m:r></w:del><w:ins><m:r><m:t>新分母</m:t></m:r></w:ins></m:den></m:f></m:oMath>'
    $rowRemoved = "<w:tr><w:trPr><w:del/></w:trPr><w:tc><w:p>$before</w:p></w:tc><w:tc><w:p><w:r><w:t>列二</w:t></w:r></w:p></w:tc></w:tr>"
    $doc = Parse (MakeDoc 'math-table.docx' "<w:p>$formula</w:p><w:tbl>$rowRemoved</w:tbl>")
    Check (VisibleText $doc).Trim() '(a+b)/(新分母)' 'formula revision accepted expression'
    $tip = $reviewText.GetMethod('Hover', [Reflection.BindingFlags]'NonPublic,Static').Invoke($null, @($doc, $doc.Points[0]))
    Check ($tip -match '修改前\s+旧分母\s+修改后\s+新分母$') $true 'formula operand hover comparison'
    Check $doc.Points[1].Before "采用`t列二" 'deleted table row preserves cell separator'

    $thread = "<w:comments xmlns:w='$w' xmlns:w14='http://schemas.microsoft.com/office/word/2010/wordml'>
        <w:comment w:id='0' w:author='甲'><w:p w14:paraId='AAAA'>$before</w:p></w:comment>
        <w:comment w:id='1' w:author='乙'><w:p w14:paraId='BBBB'>$del$ins</w:p></w:comment></w:comments>"
    $replies = "<w15:commentsEx xmlns:w15='http://schemas.microsoft.com/office/word/2012/wordml'>
        <w15:commentEx w15:paraId='BBBB' w15:paraIdParent='aaaa'/>
        <w15:commentEx w15:paraId='AAAA' w15:done='1'/></w15:commentsEx>"
    $doc = Parse (MakeDoc 'thread.docx' "<w:p>$anchor</w:p>" @{'word/comments.xml' = $thread; 'word/commentsExtended.xml' = $replies})
    Check $doc.Points[0].Resolved $true 'resolved comment thread detected'
    Check $doc.Points[0].Replies[0].Author '乙' 'reply author preserved'
    Check $doc.Points[0].Replies[0].Text '新部件' 'reply accepted wording'

    $refs = "<w:sectPr><w:headerReference r:id='head'/></w:sectPr>"
    $rels = "<Relationships><Relationship Id='head' Type='$r/header' Target='headers/head%201.xml'/></Relationships>"
    $drawing = '<w:p><w:r><w:drawing><blip xmlns="urn:img" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="pic"/></w:drawing></w:r></w:p>'
    $vml = '<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:36pt;height:15pt"><v:imagedata xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="pic"/></v:shape></w:pict></w:r></w:p>'
    $doc = Parse (MakeDoc 'header-img.docx' "<w:p>$before</w:p>$refs" @{
        'word/_rels/document.xml.rels' = $rels
        'word/headers/head 1.xml' = "<w:hdr xmlns:w='$w'><w:p>$ins</w:p>$drawing$vml</w:hdr>"
        'word/headers/_rels/head 1.xml.rels' = '<Relationships><Relationship Id="pic" Target="../media/icon.png"/></Relationships>'
        'word/media/icon.png' = 'header-png-bytes'
    })
    try {
        Check $doc.Points.Count 1 'header revision read'
        Check ([Text.Encoding]::UTF8.GetString($doc.Paragraphs[2].Runs[0].Source.Read())) 'header-png-bytes' 'header relative image relationship resolved'
        Check ([int][Math]::Round($doc.Paragraphs[3].Runs[0].ImageWidth)) 48 'VML shape width parsed in px'
        Check ([int][Math]::Round($doc.Paragraphs[3].Runs[0].ImageHeight)) 20 'VML shape height parsed in px'
    } finally { $doc.Dispose() }

    # 5. OfficeConverter target & empty/cancel checks (no COM spawned).
    Check ($converterType::Target($docFile)) ([IO.Path]::ChangeExtension($docFile, '.docx')) 'DOC target path'
    Check ($converterType::Target($xlsFile)) ([IO.Path]::ChangeExtension($xlsFile, '.xlsx')) 'XLS target path'
    $emptyDoc = Join-Path $tmp 'empty.doc'; [IO.File]::WriteAllBytes($emptyDoc, [byte[]]@())
    $job = [Activator]::CreateInstance($converterType, [object[]]@([string]$emptyDoc))
    $job.Cancel()
    $t = $job.Start()
    Check ($t.IsFaulted -and $t.Exception.InnerException -is [OperationCanceledException]) $true 'cancel before start is terminal'
    $job2 = [Activator]::CreateInstance($converterType, [object[]]@([string]$emptyDoc))
    $t2 = $job2.Start()
    Check ($t2.AsyncWaitHandle.WaitOne(5000) -and $t2.Exception.InnerException -is [IO.InvalidDataException]) $true 'empty source rejected before COM'

    # 6. Verify QuickLook host private signatures used by QuickLookWindow.
    $exe = [Reflection.Assembly]::LoadFrom((Join-Path $ql 'QuickLook.exe'))
    $common = [Reflection.Assembly]::LoadFrom((Join-Path $ql 'QuickLook.Common.dll'))
    $iviewer = $common.GetType('QuickLook.Common.Plugin.IViewer', $true)
    $window = $exe.GetType('QuickLook.ViewerWindow', $true)
    $manager = $exe.GetType('QuickLook.ViewWindowManager', $true)
    $matcher = $exe.GetType('QuickLook.PluginManager', $true)
    $inst = [Reflection.BindingFlags]'Public,NonPublic,Instance'
    $stat = [Reflection.BindingFlags]'Public,NonPublic,Static'
    $failCb = [Action[string, System.Runtime.ExceptionServices.ExceptionDispatchInfo]]
    $ok = ($matcher.GetMethod('GetInstance', $stat) -ne $null) -and
          ($manager.GetMethod('GetInstance', $stat) -ne $null) -and
          ($matcher.GetMethod('FindMatch', $inst, $null, @([string]), $null) -ne $null) -and
          ($window.GetMethod('get_Pinned', $inst) -ne $null) -and
          ($window.GetMethod('get_Plugin', $inst) -ne $null) -and
          ($window.GetMethod('UnloadPlugin', $inst) -ne $null) -and
          ($window.GetMethod('BeginShow', $inst, $null, @($iviewer, [string], $failCb), $null) -ne $null) -and
          ($window.GetField('_path', $inst).FieldType -eq [string]) -and
          ($manager.GetField('_invokedPath', $inst).FieldType -eq [string]) -and
          ($manager.GetField('_viewerWindow', $inst).FieldType -eq $window)
    Check $ok $true "QuickLook $($exe.GetName().Version) host signatures intact"
} finally {
    if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -Recurse }
}
