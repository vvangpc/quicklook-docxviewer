$ErrorActionPreference='Stop'
Set-Location -LiteralPath $PSScriptRoot
$name='QuickLook.Plugin.PatentDocxViewer'
$package=Join-Path $PSScriptRoot "dist\$name.qlplugin"
$root=Join-Path $env:APPDATA 'pooi.moe\QuickLook\QuickLook.Plugin'
$dest=Join-Path $root $name
$exe=Join-Path $env:LOCALAPPDATA 'Programs\QuickLook\QuickLook.exe'
if(!(Test-Path -LiteralPath $exe) -or !(Test-Path -LiteralPath $package)){throw 'QuickLook or package missing'}
Add-Type -AssemblyName System.IO.Compression.FileSystem
# Stage outside the plugin scan tree. A failed installation restores the previous directory.
$stageRoot=Join-Path (Split-Path $root) ('PatentDocxViewer-stage-'+[guid]::NewGuid().ToString('N'))
$stage=Join-Path $stageRoot 'new'
$backup=Join-Path $stageRoot 'previous'
[IO.Compression.ZipFile]::ExtractToDirectory($package,$stage)
$running=@(Get-Process -Name QuickLook -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $exe })
foreach($p in $running){Stop-Process -Id $p.Id;$p.WaitForExit()}
try{
    if(Test-Path -LiteralPath $dest){[IO.Directory]::Move($dest,$backup)}
    try{[IO.Directory]::Move($stage,$dest)}catch{if(Test-Path -LiteralPath $backup){[IO.Directory]::Move($backup,$dest)};throw}
}finally{Start-Process -FilePath $exe -WindowStyle Hidden}
Get-Item -LiteralPath "$dest\$name.dll"
if(Test-Path -LiteralPath $backup){Write-Output "Previous installation: $backup"}else{[IO.Directory]::Delete($stageRoot)}

