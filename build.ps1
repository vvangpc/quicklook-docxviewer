param([switch]$CompileOnly)
$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$name = 'QuickLook.Plugin.PatentDocxViewer'
$out = Join-Path $PSScriptRoot "dist\$name"
$fw = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319"
$ql = "$env:LOCALAPPDATA\Programs\QuickLook"
$sdk = "$env:APPDATA\pooi.moe\QuickLook\QuickLook.Plugin\QuickLook.Plugin.PDFViewer-Native"
New-Item -ItemType Directory -Force -Path $out | Out-Null
$refs = @("$ql\QuickLook.Common.dll","$sdk\Microsoft.Web.WebView2.Core.dll","$sdk\Microsoft.Web.WebView2.Wpf.dll")
$refs += 'PresentationFramework','PresentationCore','WindowsBase','ReachFramework' | ForEach-Object { "$fw\WPF\$_.dll" }
$refs += 'System.Xaml','System.IO.Compression','System.IO.Compression.FileSystem','System.Xml','System.Xml.Linq','System.Drawing','System.Web.Extensions','Microsoft.CSharp','System.Windows.Forms' | ForEach-Object { "$fw\$_.dll" }
$argsCsc = @('/nologo','/target:library','/platform:anycpu','/optimize+','/langversion:5','/codepage:65001',"/out:$out\$name.dll")
$argsCsc += $refs | ForEach-Object { "/reference:$_" }
$argsCsc += (Get-ChildItem src -Filter *.cs).FullName
& "$fw\csc.exe" @argsCsc
if ($LASTEXITCODE) { throw 'Plugin compilation failed' }
if ($CompileOnly) { return }
Copy-Item QuickLook.Plugin.Metadata.config $out -Force
Copy-Item src\Assets $out -Recurse -Force
Copy-Item "$sdk\Microsoft.Web.WebView2.*.dll" $out -Force
foreach ($arch in 'x64','x86','arm64') {
    $sub = "runtimes\win-$arch\native"
    New-Item -ItemType Directory -Force -Path "$out\$sub" | Out-Null
    Copy-Item "$sdk\$sub\WebView2Loader.dll" "$out\$sub" -Force
}
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
$pkg = Join-Path $PSScriptRoot "dist\$name.qlplugin"
$tmp = "$pkg.$([guid]::NewGuid().ToString('N')).tmp"
try {
    $entries=@("$name.dll",'QuickLook.Plugin.Metadata.config','Microsoft.Web.WebView2.Core.dll','Microsoft.Web.WebView2.Wpf.dll','Microsoft.Web.WebView2.WinForms.dll')
    $entries += Get-ChildItem src\Assets -File | ForEach-Object { "Assets/$($_.Name)" }
    $entries += 'x64','x86','arm64' | ForEach-Object { "runtimes/win-$_/native/WebView2Loader.dll" }
    $archive=[IO.Compression.ZipFile]::Open($tmp,'Create')
    try {
        foreach($entry in $entries) {
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive,(Join-Path $out $entry),$entry)
        }
    }finally{$archive.Dispose()}
    $archive=[IO.Compression.ZipFile]::OpenRead($tmp)
    try{
        foreach($entry in $entries){
            $inputStream=$archive.GetEntry($entry).Open()
            try{$packed=(Get-FileHash -InputStream $inputStream).Hash}finally{$inputStream.Dispose()}
            if($packed -ne (Get-FileHash -LiteralPath (Join-Path $out $entry)).Hash){throw "Package verification failed: $entry"}
        }
    }finally{$archive.Dispose()}
    if (Test-Path -LiteralPath $pkg) { [IO.File]::Replace($tmp,$pkg,[System.Management.Automation.Language.NullString]::Value) } else { [IO.File]::Move($tmp,$pkg) }
} finally { if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp } }
Get-Item -LiteralPath $pkg | Select-Object FullName,Length
