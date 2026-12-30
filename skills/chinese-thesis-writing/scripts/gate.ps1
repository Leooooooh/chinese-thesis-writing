# 动笔以前的关，给两个 ps1 用，和 gate.py 是同一道。没有开工记录、里面没有用户点头的原话的，不运行。
# 开工以前试排一页的除外：文件名是“试排.docx”，自带模板里要填的【……】大半还在。
function Test-Trial([string]$path) {
    if ([System.IO.Path]::GetFileName($path) -ne '试排.docx') { return $false }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
    try {
        $r = New-Object System.IO.StreamReader($zip.GetEntry('word/document.xml').Open(), [System.Text.Encoding]::UTF8)
        $xml = $r.ReadToEnd(); $r.Close()
    } finally { $zip.Dispose() }
    return ([regex]::Matches($xml, '【').Count -ge 20)
}
function Assert-Gate([string]$path) {
    if (Test-Trial $path) { return }
    $why = '找不到“过程/开工记录.md”'
    foreach ($d in [System.IO.Path]::GetDirectoryName($path), (Get-Location).ProviderPath) {
        for ($i = 0; $i -lt 6 -and $d; $i++) {
            foreach ($f in [System.IO.Path]::Combine($d, '过程', '开工记录.md'), [System.IO.Path]::Combine($d, '开工记录.md')) {
                if (-not [System.IO.File]::Exists($f)) { continue }
                $t = [System.IO.File]::ReadAllText($f, [System.Text.Encoding]::UTF8) -replace "`r", ''
                $miss = @()
                foreach ($c in '谈定的方案', '用户点头的原话') {
                    $m = [regex]::Match($t, "(?ms)^##[ \t]*$c[ \t]*\n(.*?)(?=^##[ \t]|\z)")
                    if (-not ($m.Groups[1].Value -replace '[\s>*\-“”"]', '')) { $miss += ('“' + $c + '”是空的') }
                }
                if (-not $miss.Count) { return }
                Write-Output ('没有运行：还没有和用户谈定。先停下来谈，用户点头以后再来。' + ($miss -join '；')); exit 3
            }
            $d = [System.IO.Path]::GetDirectoryName($d)
        }
    }
    Write-Output ('没有运行：还没有和用户谈定。先停下来谈，用户点头以后再来。' + $why); exit 3
}
