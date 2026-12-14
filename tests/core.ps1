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
function Extents($doc) {
    ($doc.Points | ForEach-Object { '{0}:{1}-{2}:{3}' -f $_.Paragraph,$_.Run,$_.EndParagraph,$_.EndRun }) -join ','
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
    Check $note[0].Resolved $false 'comment without extended metadata stays visible'
    Check (Extents $doc) '0:1-0:2,0:2-0:3,1:0-1:1' 'exclusive replacement, comment and deletion ranges'
    Check $doc.Points[0].Before '旧部件' 'replacement keeps the old text separately'
    Check $doc.Points[2].Before '旧部件' 'standalone deletion keeps the old text separately'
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
    Check $doc.Points[0].Before '已删行' 'row deletion reads its cells instead of the empty property mark'

    $rowRemoved = "<w:tr><w:trPr><w:del/></w:trPr><w:tc><w:p>$before</w:p></w:tc><w:tc>$paragraph$paragraph</w:tc></w:tr>"
    $cells = "<w:tr><w:tc><w:tcPr><w:cellDel/></w:tcPr><w:p>$before</w:p></w:tc><w:tc><w:tcPr><w:cellIns/></w:tcPr>$paragraph$paragraph</w:tc></w:tr>"
    $doc = Parse (MakeDoc 'cell-changes.docx' "<w:tbl>$rowRemoved$cells</w:tbl>")
    Check $doc.Points[0].Before "采用`t未改。`n未改。" 'previous row preserves cell and paragraph separators'
    Check $doc.Points[1].Before '采用' 'cell deletion reads its contained text'
    Check (Extents $doc) '0:0-0:1,1:0-1:1,1:2-1:5' 'row and cell ranges exclude adjacent cells'
    Check ((VisibleText $doc).Contains('采用')) $false 'row and cell previous text excluded from body'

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
    Check (($doc.Points | Where-Object Kind -eq 'replace').Before) '旧分子' 'deleted equation operand'
    Check (($doc.Points | Where-Object Kind -eq 'replace').AfterOverride) '新分子' 'local numerator excludes the opening delimiter'
    Check (($doc.Points | Where-Object Kind -eq 'comment').EndRun) -1 'end-only comment stays a point'
    foreach ($point in $doc.Points) {
        if ($point.Run -lt 0 -or $point.Run -ge $doc.Paragraphs[$point.Paragraph].Runs.Count) { throw 'Invalid nested review anchor' }
    }

    $denominator = $formula.Replace('<m:r><m:t>c+d</m:t></m:r>', '<w:del><m:r><w:delText>旧分母</w:delText></m:r></w:del><w:ins><m:r><m:t>新</m:t></m:r><m:r><m:t>分母</m:t></m:r></w:ins>')
    $innerMath = $formula.Replace('<m:oMath>', '').Replace('</m:oMath>', '')
    $oldMath = $innerMath.Replace('<m:t>', '<w:delText>').Replace('</m:t>', '</w:delText>').Replace('a+b', 'x')
    $wholeMath = "<m:oMath><w:del>$oldMath</w:del><w:ins>$innerMath</w:ins></m:oMath>"
    $doc = Parse (MakeDoc 'math-compare.docx' "<w:p>$denominator</w:p><w:p>$wholeMath</w:p><w:p><w:ins>$formula</w:ins></w:p>")
    Check (VisibleText $doc) "(a+b)/(新分母)`n(a+b)/(c+d)`n(a+b)/(c+d)" 'equation comparisons leave the full accepted expression intact'
    Check $doc.Points[0].Before '旧分母' 'deleted math text from Word delText'
    Check $doc.Points[1].Before '(x)/(c+d)' 'previous fraction retains grouping'
    Check ($entryConstructor.Invoke(@($doc, 0)).Preview) '新分母' 'local multi-run denominator excludes division delimiters'
    Check ($entryConstructor.Invoke(@($doc, 1)).Preview) '(a+b)/(c+d)' 'replacement of a full fraction keeps both delimiters'
    Check ($entryConstructor.Invoke(@($doc, 2)).Preview) '(a+b)/(c+d)' 'insertion surrounding a whole equation keeps its notation'
    $reviewText = $assembly.GetType("$ns.ReviewText")
    $tip = $reviewText.GetMethod('Hover',[Reflection.BindingFlags]'NonPublic,Static').Invoke($null,@($doc,$doc.Points[0]))
    $summary = $reviewText.GetMethod('Summary',[Reflection.BindingFlags]'NonPublic,Static').Invoke($null,@($doc))
    Check ($tip -match '修改前\s+旧分母\s+修改后\s+新分母$') $true 'hover compares just the affected operands'
    Check ($summary.Contains($tip) -and $summary.Contains('(x)/(c+d)')) $true 'summary includes clean local and whole equation comparisons'

    $oldRow = "<w:tr><w:trPr><w:del/></w:trPr><w:tc><w:p>$del$ins<w:ins>$anchor</w:ins></w:p></w:tc><w:tc><w:tcPr><w:cellIns/></w:tcPr>$paragraph</w:tc></w:tr>"
    $oldCell = "<w:tr><w:tc><w:tcPr><w:cellDel/></w:tcPr><w:p><w:moveFrom>$before</w:moveFrom><w:moveTo>$before</w:moveTo>$denominator</w:p></w:tc></w:tr>"
    $doc = Parse (MakeDoc 'removed-revisions.docx' "<w:tbl>$oldRow$oldCell</w:tbl>" @{'word/comments.xml'=$comments})
    $deleted = @($doc.Points | Where-Object Kind -eq 'delete')
    Check $deleted[0].Before '旧部件' 'removed row excludes nested inserted text and new cells'
    Check $deleted[1].Before '采用(a+b)/(旧分母)' 'removed cell restores old movement and formula operands'
    Check (@($doc.Points | Where-Object Kind -eq 'comment').Count) 1 'removed insertion still contributes comment anchors'
    $summary = $reviewText.GetMethod('Summary',[Reflection.BindingFlags]'NonPublic,Static').Invoke($null,@($doc))
    Check ($summary -match '新部件|新分母|未改。') $false 'deleted container summary never combines previous and accepted wording'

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

    $different = $ins.Replace('甲','乙')
    $edits = "<w:p>$del<w:bookmarkStart w:id='12'/><w:commentRangeStart w:id='0'/>$ins<w:commentRangeEnd w:id='0'/><w:bookmarkEnd w:id='12'/>$del$different</w:p>"
    $doc = Parse (MakeDoc 'pairing.docx' $edits @{'word/comments.xml'=$comments})
    Check (($doc.Points | ForEach-Object Kind) -join ',') 'comment,replace,delete,insert' 'pair across anchors only for the same author'
    Check (VisibleText $doc) '新部件新部件' 'pairing retains accepted text'
    $dense = Parse (MakeDoc 'dense.docx' ('<w:p>' + (($del+$ins)*3000) + '</w:p>'))
    Check $dense.Points.Count 3000 'dense changes keep a single stop for each replacement'
    Check $dense.Points[2999].Run 2999 'last dense change still maps to the correct run'
    Check $dense.Points[2999].EndRun 3000 'dense replacement boundaries do not drift'

    $blocks = "<w:ins w:author='甲'><w:p>$before</w:p><w:p>$ins<w:r><w:commentReference w:id='0'/></w:r></w:p></w:ins>"
    $doc = Parse (MakeDoc 'outer-change.docx' $blocks @{'word/comments.xml'=$comments})
    Check (($doc.Points | ForEach-Object { "$($_.Paragraph)-$($_.Run)" }) -join ',') '0-0,1-0,1-1' 'outer revision sorts before nested anchors'
    Check $doc.Paragraphs[1].Runs.Count 2 'end-of-paragraph comment has a valid run'
    Check (Extents $doc) '0:0-1:1,1:0-1:1,1:1--1:-1' 'multi-paragraph change excludes the anchor-only padding run'

    $formatted = '<w:r><w:rPr><w:rPrChange w:author="乙"/></w:rPr><w:t>新</w:t><w:t>词</w:t></w:r>'
    $moves = "<w:moveFrom w:author='甲'><w:r><w:delText>原</w:delText><w:tab/><w:delText>处</w:delText></w:r></w:moveFrom><w:moveTo w:author='甲'>$before$before</w:moveTo>"
    $body = "<w:p><w:pPr><w:pPrChange/></w:pPr>$before$del<w:ins w:author='甲'>$formatted$before</w:ins>$moves$before</w:p>"
    $doc = Parse (MakeDoc 'shared-ranges.docx' $body)
    Check (($doc.Points | ForEach-Object Kind) -join ',') 'format,replace,format,delete,move' 'format and content at the same start stay distinct'
    Check (Extents $doc) '0:0-0:8,0:1-0:4,0:1-0:3,0:4-0:5,0:5-0:7' 'paragraph, replacement, inner format and move extents'
    Check $doc.Points[3].Before "原`t处" 'move source preserves separated text'

    $footnotes = "<w:footnotes xmlns:w='$w'><w:footnote w:id='1'><w:p>$ins</w:p></w:footnote></w:footnotes>"
    $doc = Parse (MakeDoc 'footnote-range.docx' $paragraph @{'word/footnotes.xml'=$footnotes})
    Check (Extents $doc) '1:1-1:2' 'footnote label shifts both ends equally'

    $styles = "<w:styles xmlns:w='$w'>
        <w:style w:styleId='item'><w:basedOn w:val='base'/></w:style>
        <w:style w:styleId='base'><w:basedOn w:val='item'/><w:pPr><w:outlineLvl w:val='1'/><w:numPr><w:numId w:val='1'/></w:numPr></w:pPr></w:style>
        <w:style w:styleId='item'><w:pPr><w:outlineLvl w:val='0'/></w:pPr></w:style>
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
    $disabled = $second.Replace("w:val='2'","w:val='0'")
    $sub = "<w:p><w:pPr>$style<w:numPr><w:ilvl w:val='1'/></w:numPr></w:pPr>$before</w:p>"
    $removed = "<w:p><w:pPr>$style<w:rPr><w:del/></w:rPr></w:pPr>$del</w:p>"
    $doc = Parse (MakeDoc 'numbering.docx' "$item$sub$sub$disabled$second$removed$item$sub" @{'word/styles.xml'=$styles;'word/numbering.xml'=$numbering})
    Check (VisibleText $doc) "5. 采用`n5.a 采用`n5.b 采用`n采用`n1. 采用`n`n6. 采用`n6.a 采用" 'style fallback, independent counters, overrides, disabled and deleted numbering'
    Check $doc.Paragraphs[0].HeadingLevel 2 'cyclic style inheritance terminates and uses first matching style'

    $thread = "<w:comments xmlns:w='$w' xmlns:w14='http://schemas.microsoft.com/office/word/2010/wordml'>
        <w:comment w:id='0' w:author='甲'><w:p w14:paraId='AAAA'>$before</w:p></w:comment>
        <w:comment w:id='1' w:author='乙'><w:p w14:paraId='BBBB'>$del$ins</w:p></w:comment></w:comments>"
    $replies = "<w15:commentsEx xmlns:w15='http://schemas.microsoft.com/office/word/2012/wordml'>
        <w15:commentEx w15:paraId='BBBB' w15:paraIdParent='aaaa'/>
        <w15:commentEx w15:paraId='AAAA' w15:paraIdParent='bbbb' w15:done='1'/></w15:commentsEx>"
    $body = "<w:p><w:commentRangeStart w:id='0'/>$before</w:p>$drawing" + ($paragraph*3000) + "<w:p>$before<w:commentRangeEnd w:id='0'/>$ins</w:p>"
    $doc = Parse (MakeDoc 'stream.docx' $body @{'word/comments.xml'=$thread;'word/commentsExtended.xml'=$replies;
        'word/_rels/document.xml.rels'=$mediaParts['word/_rels/document.xml.rels'];'word/media/photo.png'='embedded'})
    try {
        Check $doc.Points[0].Text "采用`n乙：新部件" 'reply order and cycle safety'
        Check $doc.Points[0].Resolved $true 'resolved status taken from the root comment'
        Check $doc.Points[0].CommentText '采用' 'original comment body kept separate from its replies'
        Check $doc.Points[0].Replies.Count 1 'reply cycle does not duplicate the root'
        Check $doc.Points[0].Replies[0].Author '乙' 'reply author is independently available'
        Check $doc.Points[0].Replies[0].Text '新部件' 'reply contains only accepted wording'
        Check (Extents $doc) '0:0-3002:1,3002:1-3002:2' 'cross-block comment stops before insertion'
        Check $doc.Points[1].Paragraph 3002 'nested archive reads preserve the main XML cursor'
        Check $doc.Paragraphs[1].Runs[0].Commented $true 'cross-block comment highlights the image'
        Check $doc.Paragraphs[3002].Runs[0].Commented $true 'cross-block comment covers the last paragraph'
        Check $doc.Paragraphs[3002].Runs[1].Commented $false 'cross-block comment ends before insertion'
        Check ([Text.Encoding]::UTF8.GetString($doc.Paragraphs[1].Runs[0].Source.Read())) 'embedded' 'image remains readable after streaming the main story'
    } finally { $doc.Dispose() }

    $body = "<w:p><w:commentRangeStart w:id='0'/>$before<w:commentRangeStart w:id='1'/>$before</w:p><w:p>$before<w:commentRangeEnd w:id='0'/>$before<w:commentRangeEnd w:id='1'/>$before</w:p>"
    $doc = Parse (MakeDoc 'overlap.docx' $body @{'word/comments.xml'=$thread})
    Check (Extents $doc) '0:0-1:1,0:1-1:2' 'overlapping comments keep independent cross-paragraph endpoints'

    $linked = $replies.Replace("w15:paraIdParent='bbbb' w15:done='1'", "w15:done='true'")
    $body = "<w:p><w:commentRangeStart w:id='1'/>$anchor<w:commentRangeEnd w:id='1'/><w:r><w:commentReference w:id='1'/></w:r></w:p>"
    $doc = Parse (MakeDoc 'thread-anchors.docx' $body @{'word/comments.xml'=$thread;'word/commentsExtended.xml'=$linked})
    Check (Extents $doc) '0:0-0:1' 'independently anchored reply and parent share one point'
    Check $doc.Points[0].Resolved $true 'parent resolution applies even if the reply anchor occurs first'
    Check $doc.Points[0].Author '甲' 'reply anchor does not replace the main author'
    Check $doc.Points[0].Replies[0].Author '乙' 'reply anchor keeps the independent author'

    $mathThread = "<w:comments xmlns:w='$w' xmlns:m='$m' xmlns:w14='http://schemas.microsoft.com/office/word/2010/wordml'>
        <w:comment w:id='0' w:author='甲'><w:p w14:paraId='AAAA'>$before$formula</w:p></w:comment>
        <w:comment w:id='1' w:author='乙'><w:p w14:paraId='BBBB'><w:del>$formula</w:del>$denominator</w:p></w:comment></w:comments>"
    $doc = Parse (MakeDoc 'comment-equations.docx' "<w:p>$anchor</w:p>" @{'word/comments.xml'=$mathThread;'word/commentsExtended.xml'=$linked})
    Check $doc.Points[0].CommentText '采用(a+b)/(c+d)' 'comment preserves fraction notation exactly once'
    Check $doc.Points[0].Replies[0].Text '(a+b)/(新分母)' 'reply keeps only the accepted equation'
    $summary = $reviewText.GetMethod('Summary',[Reflection.BindingFlags]'NonPublic,Static').Invoke($null,@($doc))
    Check ($summary.Contains('采用(a+b)/(c+d)') -and $summary.Contains('(a+b)/(新分母)')) $true 'comment and reply equations survive summary copy'
    $r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $refs = "<w:sectPr xmlns:r='$r'><w:headerReference r:id='head'/><w:headerReference r:id='repeat'/><w:footerReference r:id='outside'/></w:sectPr>"
    $rels = "<Relationships><Relationship Id='head' Type='$r/header' Target='headers/head%201.xml'/>
        <Relationship Id='repeat' Type='$r/header' Target='/word/headers/head%201.xml'/>
        <Relationship Id='outside' Type='$r/footer' TargetMode='External' Target='footer.xml'/></Relationships>"
    $doc = Parse (MakeDoc 'sections.docx' "$paragraph$refs" @{
        'word/_rels/document.xml.rels'=$rels;'word/headers/head 1.xml'="<w:hdr xmlns:w='$w'><w:p>$ins</w:p>$drawing</w:hdr>"
        'word/footer.xml'="<w:ftr xmlns:w='$w'><w:p>$del</w:p></w:ftr>"
        'word/headers/_rels/head 1.xml.rels'="<Relationships><Relationship Id='photo' Target='../media/icon.png'/></Relationships>"
        'word/media/icon.png'='header image'})
    try {
        Check $doc.Points.Count 1 'duplicate headers and external footers do not add extra points'
        Check ([Text.Encoding]::UTF8.GetString($doc.Paragraphs[2].Runs[0].Source.Read())) 'header image' 'header resolves its own image relationships'
    } finally { $doc.Dispose() }

    $alternate = "<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'><mc:Choice Requires='other'><w:p>$del</w:p></mc:Choice><mc:Fallback><w:p>$ins</w:p></mc:Fallback></mc:AlternateContent>"
    $doc = Parse (MakeDoc 'alternate.docx' ($alternate+$paragraph))
    Check $doc.Points.Count 1 'compatible block branch yields one review point'
    Check (VisibleText $doc) "新部件`n未改。" 'compatible block branch and following sibling read once'

    $cancelled = [Threading.CancellationToken]::new($true)
    $failure = $null
    try { [void]$reader.Invoke($null,@($file.psobject.BaseObject,$cancelled)) }
    catch { $failure=$_.Exception.GetBaseException() }
    Check ($failure -is [OperationCanceledException]) $true 'cancelled preview never starts a new read'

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
