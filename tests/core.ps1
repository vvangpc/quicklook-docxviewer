$ErrorActionPreference='Stop'
Set-Location -LiteralPath (Split-Path $PSScriptRoot)
& .\build.ps1 -CompileOnly
Add-Type -AssemblyName System.IO.Compression.FileSystem
$ql="$env:LOCALAPPDATA\Programs\QuickLook"
$sdk="$env:APPDATA\pooi.moe\QuickLook\QuickLook.Plugin\QuickLook.Plugin.PDFViewer-Native"
[void][Reflection.Assembly]::LoadFrom("$ql\QuickLook.Common.dll")
[void][Reflection.Assembly]::LoadFrom("$sdk\Microsoft.Web.WebView2.Core.dll")
[void][Reflection.Assembly]::LoadFrom("$sdk\Microsoft.Web.WebView2.Wpf.dll")
$dll=(Resolve-Path 'dist\QuickLook.Plugin.PatentDocxViewer\QuickLook.Plugin.PatentDocxViewer.dll').Path
$assembly=[Reflection.Assembly]::LoadFrom($dll)
$ns='QuickLook.Plugin.PatentDocxViewer'
$tmp=Join-Path ([IO.Path]::GetTempPath()) ('patent-reader-test-'+[guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($tmp)
function Check($actual,$expected,$what) { if($actual -cne $expected){ throw "$what expected <$expected>, got <$actual>" }; Write-Output "PASS $what" }
function PackageFile($name,$parts){
    $file=Join-Path $tmp $name
    $z=[IO.Compression.ZipFile]::Open($file,'Create')
    try {foreach($part in $parts.Keys){$entry=$z.CreateEntry($part);$sw=[IO.StreamWriter]::new($entry.Open());try{$sw.Write($parts[$part])}finally{$sw.Dispose()}}}finally{$z.Dispose()}
    $file
}
$w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$m='http://schemas.openxmlformats.org/officeDocument/2006/math'
function Body($s){"<w:document xmlns:w='$w' xmlns:m='$m'><w:body>$s</w:body></w:document>"}
function Parse($f){$assembly.GetType("$ns.DocxReader").GetMethod('Read').Invoke($null,@($f.psobject.BaseObject,$tmp.psobject.BaseObject,[Threading.CancellationToken]::None))}
function Sniff($f){$assembly.GetType("$ns.Package").GetMethod('Perspective').Invoke($null,@($f.psobject.BaseObject,[Threading.CancellationToken]::None))}
try {
    $v=[Activator]::CreateInstance($assembly.GetType("$ns.Plugin"))
    foreach($ext in '.doc','.DOCX','.xls'){Check ($v.CanHandle("sample$ext")) $true "route $ext"}
    foreach($ext in '.xlsx','.pptx','.docm'){Check ($v.CanHandle("sample$ext")) $false "pass through $ext"}
    Check ($v.CanHandle('~$sample.docx')) $false 'Office temporary file'
    $selection=$assembly.GetType("$ns.FixedSelection")
    $flags=[Reflection.BindingFlags]'Instance,NonPublic'
    $reference=$selection.GetConstructor($flags,$null,@([string]),$null).Invoke(@("清晨。`r卷宗  `r归档"))
    $correct=$selection.GetMethod('Correct',$flags)
    Check ($correct.Invoke($reference,@("晨。 `r`n卷"))) "晨。`r`n卷" 'remove fixed-layout paragraph padding'
    Check ($correct.Invoke($reference,@("卷宗   `r`n归"))) "卷宗  `r`n归" 'preserve intentional paragraph-end spaces'
    Check ($correct.Invoke($reference,@("卷宗  `r`n归"))) "卷宗  `r`n归" 'preserve exact native selection'
    $validate=$assembly.GetType("$ns.StorageInfo").GetMethod('ValidateLegacyContainer',[Reflection.BindingFlags]'Static,NonPublic')
    foreach($ext in '.doc','.xls'){
        $broken=Join-Path $tmp ('truncated'+$ext)
        [IO.File]::WriteAllBytes($broken,[byte[]](208,207,17,224,161,177,26,225))
        $failure=$null
        try{$validate.Invoke($null,@($broken.psobject.BaseObject,($ext -eq '.doc')))}catch{$failure=$_.Exception.GetBaseException()}
        Check ($failure -is [IO.InvalidDataException]) $true "reject truncated $ext before Office import"
    }
    $paragraph='<w:p><w:r><w:t>普通合同</w:t></w:r></w:p>'
    $normal=PackageFile 'ordinary.docx' @{'word/document.xml'=(Body $paragraph);'word/comments.xml'="<w:comments xmlns:w='$w'/>"}
    Check (Sniff $normal) $false 'empty comments part'
    $changes='<w:p><w:commentRangeStart w:id="0"/><w:del w:author="A"><w:r><w:delText>轴承</w:delText></w:r></w:del><w:ins w:author="A"><w:r><w:t>电机</w:t></w:r></w:ins><w:commentRangeEnd w:id="0"/></w:p>'
    $f=PackageFile 'revision.docx' @{'word/document.xml'=(Body (($paragraph*2500)+$changes))}
    Check (Sniff $f) $true 'single late revision'
    $comments="<w:comments xmlns:w='$w'><w:comment w:id='0' w:author='A'><w:p><w:r><w:t>核对</w:t></w:r></w:p></w:comment></w:comments>"
    $formula='<m:oMath><m:f><m:num><m:r><m:t>a+b</m:t></m:r></m:num><m:den><m:r><m:t>c+d</m:t></m:r></m:den></m:f></m:oMath>'
    $f=PackageFile 'review.docx' @{'word/document.xml'=(Body ($changes+"<w:p>$formula</w:p>"));'word/comments.xml'=$comments}
    $r=Parse $f
    Check $r.fullText ("电机"+[Environment]::NewLine+'(a+b)/(c+d)') 'final text and fraction grouping'
    Check $r.comments[0].quoteOriginal '轴承' 'original quote'
    Check $r.comments[0].quoteFinal '电机' 'final quote'
    Check $r.revisions.Count 1 'adjacent replacement'
    Check ($r.views['final'].Contains('<mfrac') -or $r.views['final'].Contains(':mfrac')) $true 'fraction markup'
    $numbering="<w:numbering xmlns:w='$w'><w:abstractNum w:abstractNumId='0'><w:lvl w:ilvl='0'><w:start w:val='1'/><w:numFmt w:val='decimal'/><w:lvlText w:val='%1.'/></w:lvl></w:abstractNum><w:num w:numId='7'><w:abstractNumId w:val='0'/></w:num></w:numbering>"
    $auto='<w:p><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr></w:pPr><w:r><w:t>一种装置，其特征在于，包括底座10。</w:t></w:r></w:p>'
    $f=PackageFile 'untitled.docx' @{'word/document.xml'=(Body $auto);'word/numbering.xml'=$numbering}
    Check (Sniff $f) $true 'untitled automatic first claim'
    $autoDoc=Parse $f
    Check $autoDoc.fullText '1. 一种装置，其特征在于，包括底座10。' 'automatic numbering'
    $autoDoc.Analyze(); Check $autoDoc.defaultTab 'claims' 'automatic first claim tab'
    $sections=@('权利要求书','1. 一种底座装置，其特征在于包括外壳。','2. 根据权利要求1所述的装置。','3. 根据权利要求1或5所述的装置。','4. 根据权利要求1或3所述的装置。','具体实施方式','图中：10-底座；10-外壳；12-密封圈；24-密封圈；31-第一外壳；32-第二外壳。','尺寸10mm，2026年，图1。')
    $xml=($sections | ForEach-Object { "<w:p><w:r><w:t>$_</w:t></w:r></w:p>" }) -join ''
    $f=PackageFile 'structure.docx' @{'word/document.xml'=(Body $xml)}
    $r=Parse $f; $r.Analyze()
    Check $r.claims.Count 4 'claim boundary'
    Check ($r.warnings.text -like '*权3 引用权5*').Count 1 'invalid reference'
    Check ($r.warnings.text -like '*多项从权4 引用了多项从权3*').Count 1 'multiple dependency'
    Check ($r.signs.sign -join ',') '10,12,24,31,32' 'signs and noise filtering'
    Check (($r.signs[0].hits.name -join ',')) '底座,外壳' 'same sign different names'
    Check ($r.signs[3].hits[0].name) '第一外壳' 'preserve qualifier'
    $msg=''
    $copied=$r.Extract('claims','comments','不存在',$true,[ref]$msg)
    Check ($copied.Contains('4. 根据权利要求1或3')) $true 'full claim export ignores review filters'
    Check ($copied.Contains('具体实施方式')) $false 'claims stop at description'
    Check ($r.Extract('reviews','all','无人',$false,[ref]$msg)) '' 'empty reviews preserve clipboard'
    $threadXml="<w:comments xmlns:w='$w' xmlns:w14='http://schemas.microsoft.com/office/word/2010/wordml'><w:comment w:id='0' w:author='A'><w:p w14:paraId='1'><w:r><w:t>主意见</w:t></w:r></w:p></w:comment><w:comment w:id='1' w:author='B'><w:p w14:paraId='2'><w:r><w:t>单独回复</w:t></w:r></w:p></w:comment></w:comments>"
    $extends="<x:commentsEx xmlns:x='http://schemas.microsoft.com/office/word/2012/wordml'><x:commentEx x:paraId='1' x:done='1'/><x:commentEx x:paraId='2' x:paraIdParent='1'/></x:commentsEx>"
    $f=PackageFile 'thread.docx' @{'word/document.xml'=(Body $changes);'word/comments.xml'=$threadXml;'word/commentsExtended.xml'=$extends}
    $r=Parse $f
    $reply=$r.Extract('reviews','all','B',$false,[ref]$msg)
    Check ($reply.Contains('单独回复') -and !$reply.Contains('主意见') -and $reply.Contains('主批注 0 条，回复 1 条')) $true 'reply author independently matched'
    Check ($r.Extract('reviews','all','B',$true,[ref]$msg)) '' 'resolved thread hides replies'
    $deleted='<w:p><w:pPr><w:rPr><w:del/></w:rPr></w:pPr><w:r><w:t>合并</w:t></w:r></w:p>'
    $sup='<w:p><w:r><w:t>H</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t>2</w:t></w:r><w:r><w:t>O</w:t></w:r></w:p>'
    $row='<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>'
    $f=PackageFile 'table.docx' @{'word/document.xml'=(Body ($deleted+$sup+'<w:tbl>'+$row+$row.Replace('<w:tr>','<w:tr><w:trPr><w:del/></w:trPr>')+'</w:tbl>'))}
    $r=Parse $f
    Check $r.fullText ("合并H₂O"+[Environment]::NewLine+"A"+[char]9+"B") 'merged paragraph, subscript and deleted table row'
} finally {if([IO.Path]::GetFullPath($tmp).StartsWith([IO.Path]::GetTempPath()) -and (Split-Path -Leaf $tmp) -like 'patent-reader-test-*'){Remove-Item -LiteralPath $tmp -Recurse -Force}}

