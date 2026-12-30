# 打开和收尾 Word 的几句，给两个 ps1 共用。收尾一律不抛错，不改退出码；没关掉的如实写出来。
function Get-WordIds { return @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id }) }
function Invoke-NoSave($obj, [string]$method) {
    # 不存盘地调 Close 或 Quit；0 就是不存盘。成了返回空串，不成返回原因。
    # 有的电脑上这两个方法的参数要写成 [ref]，不写就报“should be a PSReference”；还不行就绕过 PowerShell 的参数检查直接调
    try { [void]$obj.$method([ref]0); return '' } catch { $first = $_.Exception.Message }
    try { [void][System.__ComObject].InvokeMember($method, [System.Reflection.BindingFlags]::InvokeMethod, $null, $obj, [object[]]@(0)); return '' }
    catch { return ($method + ' 不成：' + $first + '；换一种办法：' + $_.Exception.GetBaseException().Message) }
}
function Close-Word($word, $docs, $before) {
    # $before 是打开 Word 以前就有的进程号，用来认出这次开的是哪一个
    if (-not $word) { return }
    try {
        $mine = @(Get-WordIds | Where-Object { @($before) -notcontains $_ }); $why = @()
        foreach ($d in $docs) { if ($d) { $m = Invoke-NoSave $d 'Close'; if ($m) { $why += $m } } }
        $m = Invoke-NoSave $word 'Quit'; if ($m) { $why += $m }
        foreach ($o in @($docs) + $word) { if ($o) { try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($o) } catch {} } }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        $left = $mine
        for ($i = 0; $i -lt 30 -and $left.Count; $i++) { Start-Sleep -Milliseconds 500; $now = Get-WordIds; $left = @($mine | Where-Object { $now -contains $_ }) }
        if ($left.Count -eq 1 -and $mine.Count -eq 1) { Write-Output ('留意：这次开的 Word 没有关掉，进程号 ' + $left[0]) }
        elseif ($left.Count) { Write-Output ('留意：Word 可能没有关掉，运行期间新出现、现在还在的进程号有 ' + ($left -join '、') + '，分不清哪个是这次开的') }
        elseif (-not $mine.Count -and $why.Count) { Write-Output '留意：Word 可能没有关掉，认不出进程号' }
        foreach ($m in $why) { Write-Output ('收尾时出错：' + $m) }
    } catch { Write-Output ('收尾时出错：' + $_.Exception.Message) }
}
