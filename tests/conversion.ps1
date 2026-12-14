param([string]$AssemblyPath = "$PSScriptRoot\..\dist\QuickLook.Plugin.PatentDocxViewer\QuickLook.Plugin.PatentDocxViewer.dll")
$ErrorActionPreference = 'Stop'
$type = [Reflection.Assembly]::LoadFrom((Resolve-Path -LiteralPath $AssemblyPath).Path).GetType('QuickLook.Plugin.PatentDocxViewer.OfficeConversion', $true)
$publish = $type.GetMethod('Publish', [Reflection.BindingFlags]'Instance,NonPublic')
$stagedFile = $type.GetField('temp', [Reflection.BindingFlags]'Instance,NonPublic')
$root = Join-Path ([IO.Path]::GetTempPath()) ('ql-conversion-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($root)
try {
    foreach ($ext in 'DOC', 'XLS') {
        $source = Join-Path $root "源件.$ext"
        $target = Join-Path $root ('源件.' + $ext.ToLowerInvariant() + 'x')
        if ($type::Target($source) -cne $target) { throw "目标扩展名错误 $ext" }

        # An empty source fails before COM activation. Cancellation before Start must also be terminal.
        [IO.File]::WriteAllBytes($source, [byte[]]@())
        $job = [Activator]::CreateInstance($type, [object[]]@([string]$source))
        $job.Cancel()
        $task = $job.Start()
        if (!$task.IsFaulted -or $task.Exception.InnerException -isnot [OperationCanceledException]) { throw '取消后重新启动' }

        $job = [Activator]::CreateInstance($type, [object[]]@([string]$source))
        $task = $job.Start()
        if (![object]::ReferenceEquals($task, $job.Start())) { throw '重复创建任务' }
        if (!$task.AsyncWaitHandle.WaitOne(5000) -or $task.Exception.InnerException -isnot [IO.InvalidDataException]) { throw '空文件未拦截' }
        if ([IO.File]::Exists($target) -or (Get-ChildItem -LiteralPath $root -Filter '~$QL-*' -Force)) { throw '失败或取消留下产物' }

        $cancelled = [Activator]::CreateInstance($type, [object[]]@([string]$source))
        $cancelled.Cancel()
        try {
            [void]$publish.Invoke($cancelled, @())
            throw '取消后仍可发布'
        } catch {
            if ($_.Exception.GetBaseException() -isnot [OperationCanceledException]) { throw }
        }
        $suffix = [IO.Path]::GetExtension($target)
        foreach ($name in '源件', '源件_已转换', '源件_已转换 (2)') {
            $job = [Activator]::CreateInstance($type, [object[]]@([string]$source))
            [IO.File]::WriteAllText($stagedFile.GetValue($job), $name)
            $actual = $publish.Invoke($job, @())
            if ($job.Start().Result -cne $actual) { throw '发布的最终路径与任务结果不同' }
            if ($actual -cne (Join-Path $root ($name + $suffix))) { throw "命名错误 $actual" }
        }
        foreach ($name in '源件', '源件_已转换', '源件_已转换 (2)') {
            if ([IO.File]::ReadAllText((Join-Path $root ($name + $suffix))) -cne $name) { throw "文件被覆盖 $name" }
        }
        $job = [Activator]::CreateInstance($type, [object[]]@([string]$source))
        try {
            [void]$publish.Invoke($job, @())
            throw '缺少暂存文件时错误发布'
        } catch {
            if ($_.Exception.GetBaseException() -isnot [IO.FileNotFoundException]) { throw }
        }
    }
    'Conversion lifecycle and publication checks passed (no Office).'
}
finally {
    foreach ($file in [IO.Directory]::GetFiles($root)) { [IO.File]::Delete($file) }
    [IO.Directory]::Delete($root)
}
