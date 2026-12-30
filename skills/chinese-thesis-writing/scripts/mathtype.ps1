# 把稿子里的公式记号逐个换成 MathType 公式。用这台电脑上的 Word 和 MathType 来做，不显示窗口。
#   检查能不能用：powershell -NoProfile -ExecutionPolicy Bypass -File mathtype.ps1 -Check
#   转换：        powershell -NoProfile -ExecutionPolicy Bypass -File mathtype.ps1 -Docx 论文.docx
# 转换要有同名的“论文.公式.json”，由 build_docx.py 或 mathtype.py mark 生成。
# 做法：每个公式先在一份空白稿里交给 MathType 转，转成了再搬进论文里记号的位置；转不成的，论文里仍是记号，不会留下半个公式。
# 退出码：0 全部转成；1 有没转成的，或者转换用不了；3 没有装 MathType，或者没有开工记录，见 gate.ps1。
param([string]$Docx, [switch]$Check, [string]$Json = '')
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'word_close.ps1')
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

if (-not (Test-Path 'Registry::HKEY_CLASSES_ROOT\Equation.DSMT4')) { Write-Output 'mathtype=没有装'; exit 3 }
if (-not $Check -and -not $Docx) { Write-Output '要写 -Docx 或 -Check'; exit 1 }
if (-not $Check) { . (Join-Path $PSScriptRoot 'gate.ps1'); Assert-Gate (Resolve-Path -LiteralPath $Docx).Path }

$script:word = $null; $script:pad = $null; $doc = $null; $wordIds = Get-WordIds; $script:macro = $null
$names = 'MTCommand_TeXToggle', 'MathTypeCommands.UILib.MTCommand_TeXToggle'

function Open-Word {
    $script:word = New-Object -ComObject Word.Application
    $script:word.Visible = $false
    $script:word.DisplayAlerts = 0
    # MathType 的命令是 Word 宏，这里不能禁用宏
    $script:word.AutomationSecurity = 1
    $script:pad = $script:word.Documents.Add()
}
function Load-Commands {
    # 正常情况 Word 启动时自己会加载；没有加载的，找到 MathType 自带的模板加进来，只对这一次有效
    $roots = @()
    foreach ($k in 'HKLM:\SOFTWARE\WOW6432Node\Design Science\DSMT7\Directories', 'HKLM:\SOFTWARE\Design Science\DSMT7\Directories', 'HKLM:\SOFTWARE\WOW6432Node\Design Science\DSMT6\Directories') {
        if (Test-Path $k) { $p = Get-ItemProperty $k; foreach ($n in 'AppSystemDir32', 'AppSystemDir64', 'ProgramDir') { if ($p.$n) { $roots += (Split-Path -Parent $p.$n); $roots += $p.$n } } }
    }
    $roots += "${env:ProgramFiles(x86)}\MathType", "$env:ProgramFiles\MathType"
    foreach ($r in ($roots | Select-Object -Unique)) {
        if (-not (Test-Path -LiteralPath $r)) { continue }
        $f = Get-ChildItem -LiteralPath $r -Recurse -Filter 'MathType Commands*.dotm' -ErrorAction SilentlyContinue | Sort-Object Name -Descending | Select-Object -First 1
        if ($f) { try { [void]$script:word.AddIns.Add($f.FullName, $true); return $true } catch {} }
    }
    return $false
}
function Try-Toggle([string]$text) {
    # 在空白稿里转一个；成了返回那个对象，不成返回 $null
    $script:pad.Activate()
    [void]$script:pad.Content.Delete()
    $script:pad.Content.InsertBefore($text)
    $script:pad.Content.Font.Size = 12
    $script:pad.Range(0, $text.Length).Select()
    $run = $names; if ($script:macro) { $run = @($script:macro) }
    foreach ($m in $run) {
        try { [void]$script:word.Run($m); $script:macro = $m; break } catch { $script:why = $_.Exception.Message }
    }
    if (-not $script:macro) { return $null }
    if ($script:pad.InlineShapes.Count -ne 1) { $script:why = '转完没有得到一个公式'; return $null }
    $s = $script:pad.InlineShapes.Item(1)
    $id = ''; try { $id = $s.OLEFormat.ProgID } catch {}
    if ($id -notlike 'Equation.DSMT*') { $script:why = "得到的是 $id"; return $null }
    $rest = ($script:pad.Content.Text -replace '[\x00-\x20]', '') -replace '/', ''
    if ($rest) { $script:why = "公式外面多出 $rest"; return $null }
    return $s
}
function Convert-Tex([string]$tex, [bool]$display) {
    if ($display) { $tries = @("\[$tex\]", ('$\displaystyle{' + $tex + '}$')) } else { $tries = @(('$' + $tex + '$'), ('${' + $tex + '}$')) }
    foreach ($t in $tries) { $s = Try-Toggle $t; if ($s) { return $s } }
    return $null
}

$code = 1
try {
    Open-Word
    $s = Convert-Tex '\frac{a_{1}}{b}=\sqrt{c}' $true
    if (-not $s -and -not $script:macro) { if (Load-Commands) { $s = Convert-Tex '\frac{a_{1}}{b}=\sqrt{c}' $true } }
    if (-not $s) {
        Write-Output "mathtype=装了，转不了：$script:why"
        Write-Output '先打开一次 MathType，看是不是没有激活、试用到期，或者弹着窗口；再打开 Word，看菜单上有没有 MathType'
    }
    elseif ($Check) { Write-Output 'mathtype=可以用'; $code = 0 }
    else {
        $path = (Resolve-Path -LiteralPath $Docx).Path
        if (-not $Json) { $Json = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($path), [System.IO.Path]::GetFileNameWithoutExtension($path) + '.公式.json') }
        $list = @((Get-Content -LiteralPath $Json -Raw -Encoding UTF8 | ConvertFrom-Json) | ForEach-Object { $_ } | Where-Object { $_.tag })
        $doc = $script:word.Documents.Open($path, $false, $false, $false)
        $ok = 0; $bad = @()
        foreach ($q in $list) {
            $r = $doc.Content; $f = $r.Find; $f.ClearFormatting()
            if (-not $f.Execute($q.tag, $true, $false, $false, $false, $false, $true, 0, $false)) { $bad += "$($q.tag) 稿子里找不到这个记号，可能已经转过"; continue }
            $s = Convert-Tex $q.tex ([bool]$q.display)
            if (-not $s) { $bad += "$($q.tag) $script:why：$($q.tex)"; continue }
            $before = $doc.InlineShapes.Count; $at = $r.Start; $len = $q.tag.Length
            # 先插在记号前面，插成了才删记号
            $to = $doc.Range($at, $at)
            try { $to.FormattedText = $s.Range.FormattedText } catch {}
            if ($doc.InlineShapes.Count -ne $before + 1) {
                try { $s.Range.Copy(); $to = $doc.Range($at, $at); $to.Paste() } catch { $script:why = $_.Exception.Message }
            }
            if ($doc.InlineShapes.Count -ne $before + 1) { $bad += "$($q.tag) 转成了，搬不进论文：$script:why"; continue }
            $r = $doc.Content; $f = $r.Find; $f.ClearFormatting()
            if ($f.Execute($q.tag, $true, $false, $false, $false, $false, $true, 0, $false)) { [void]$r.Delete() }
            $ok++
        }
        $doc.Save()
        Write-Output "公式 $($list.Count) 个，转成 $ok 个"
        foreach ($b in $bad) { Write-Output "没有转成：$b" }
        if ($bad.Count -eq 0) { $code = 0 }
    }
}
catch { Write-Output ('出错：' + $_.Exception.Message) }
finally { Close-Word $script:word @($doc, $script:pad) $wordIds }
exit $code
