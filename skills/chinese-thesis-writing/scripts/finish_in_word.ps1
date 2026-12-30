# 用 Word 更新目录、编号和页码，存盘，导出同名 PDF。不显示窗口，不弹对话框。
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File finish_in_word.ps1 -Docx 论文.docx
# 没有开工记录的不运行，退出码 3，见 gate.ps1
# -NoSave 只导出 PDF，不改 docx
# 稿子里还有没转成 MathType 的公式记号时不导出，退出码 2。最后列出页底空白超过两成的页。
param([Parameter(Mandatory=$true)][string]$Docx, [switch]$NoSave)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
$path = (Resolve-Path -LiteralPath $Docx).Path
. (Join-Path $PSScriptRoot 'gate.ps1')
Assert-Gate $path
. (Join-Path $PSScriptRoot 'word_close.ps1')
$pdf = [System.IO.Path]::ChangeExtension($path, '.pdf')
$wordIds = Get-WordIds
$word = New-Object -ComObject Word.Application
$doc = $null; $code = 0
function Update-All($d) {
    # MathType 公式也是一种域（58），更新它会惊动 MathType。按公式把全文隔成几段，一段一段更新，比逐个域快得多
    $pos = 0
    foreach ($s in $d.InlineShapes) {
        if ($s.Type -ne 1) { continue }
        $end = $s.Range.Start
        if ($end -gt $pos) { [void]$d.Range($pos, $end).Fields.Update() }
        $pos = $s.Range.End
    }
    if ($pos -lt $d.Content.End) { [void]$d.Range($pos, $d.Content.End).Fields.Update() }
    foreach ($t in $d.TablesOfContents) { $t.Update() }
}
function Show-Gaps($d, $pages) {
    # 比较每页最后一行和版心下边的距离。一节（Word 的节）末尾的空白不算
    if ($pages -lt 2) { return }
    $out = @(); $seen = $false; $why = ''
    for ($p = 1; $p -lt $pages; $p++) {
        try {
            $start = $d.GoTo(1, 1, $p + 1).Start
            if ($start -lt 3) { continue }
            $last = $d.Range($start - 1, $start)
            if ($last.Text -eq [string][char]12) { continue }
            $end = $d.Range($start - 1, $start - 1); $y = [double]$end.Information(6)
            if ($y -le 0) { continue }
            $seen = $true; $ps = $end.PageSetup; $body = $ps.PageHeight - $ps.TopMargin - $ps.BottomMargin
            $gap = ($ps.PageHeight - $ps.BottomMargin - $y - 20) / $body
            if ($gap -le 0.2) { continue }
            $next = $d.Range($start, $start).Paragraphs.Item(1); $kind = '文字'
            if ($next.Range.InlineShapes.Count) { $kind = '图'; $c = $next.Next(1); for ($k = 0; $k -lt 4 -and $c -and $c.Range.Text -notmatch '^\s*图'; $k++) { $c = $c.Next(1) }; if ($c) { $kind += '，' + $c.Range.Text.Trim() } }
            elseif ($next.Range.Information(12)) { $kind = '表' }
            else { $t = $next.Range.Text.Trim(); $kind += '，' + $t.Substring(0, [Math]::Min(20, $t.Length)) }
            $out += ('空白 PDF 第 {0} 页，空 {1:P0}，下一页开头是{2}' -f $p, $gap, $kind)
        } catch { $why = $_.Exception.Message }
    }
    if (-not $seen) { Write-Output ('空白 量不出来，逐页看 PDF。' + $why) } else { Write-Output ('空白超过两成的页 ' + $out.Count + ' 处'); $out }
}
try {
    $word.Visible = $false; $word.ScreenUpdating = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $doc = $word.Documents.Open($path, $false, $false, $false)
    if ($doc.Content.Text -match '@@EQ\d{4}@@') {
        Write-Output '还有公式没有转成 MathType，先运行 mathtype.ps1'; $code = 2
    }
    else {
        foreach ($i in 1..2) { $doc.Repaginate(); Update-All $doc }
        $doc.Repaginate()
        $bad = ([regex]::Matches($doc.Content.Text, 'Error!|错误[！!]')).Count
        if (-not $NoSave) { $doc.Save() }
        # 按 PDF/A 导出，字体全部嵌入；倒数第四个参数是按标题做书签
        $doc.ExportAsFixedFormat($pdf, 17, $false, 0, 0, 1, 1, 0, $true, $true, 1, $true, $true, $true)
        $pages = $doc.ComputeStatistics(2)
        Write-Output ("pages=" + $pages + " broken_fields=" + $bad)
        if ($doc.OMaths.Count) { Write-Output ("留意：还有 " + $doc.OMaths.Count + " 个 Word 自带的公式") }
        Write-Output $pdf
        Show-Gaps $doc $pages
    }
}
finally { Close-Word $word @($doc) $wordIds }
exit $code
