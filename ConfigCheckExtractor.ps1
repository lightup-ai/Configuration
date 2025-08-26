# ==========================================
# 区塊抽出ツール
# 入力: 複数行テキスト (No.xxx ～ OK/NG)
# 出力: CSV (Shift-JIS固定)
# ==========================================

# --- 入力ファイルのパス ---
$inputFile = Read-Host "処理するテキストファイルのパスを入力してください（例: C:\data\input.txt）"

if (-not (Test-Path $inputFile)) {
    Write-Host "入力ファイルが存在しません：$inputFile" -ForegroundColor Red
    exit 1
}

# --- 出力ファイルのパス ---
$outputFile = Read-Host "出力CSVファイルのパスを入力してください（例: C:\data\output.csv）"

# --- エンコーディング選択 ---
Write-Host "入力ファイルの文字コードを選択してください："
Write-Host " 1 = UTF-8 (推奨)"
Write-Host " 2 = Shift_JIS (Default)"
Write-Host " 3 = UTF-16 LE (Unicode)"
Write-Host " 4 = UTF-16 BE"
Write-Host " 5 = ASCII"
Write-Host " 6 = OEM (コンソール既定)"
$encChoice = Read-Host "番号を入力（未入力ならUTF-8）"

switch ($encChoice) {
    '2' { $inputEncoding = 'Default' }
    '3' { $inputEncoding = 'Unicode' }
    '4' { $inputEncoding = 'BigEndianUnicode' }
    '5' { $inputEncoding = 'Ascii' }
    '6' { $inputEncoding = 'OEM' }
    default { $inputEncoding = 'UTF8' }
}

# --- 入力ファイル読み込み & BOM 除去 ---
try {
    $rawContent = Get-Content -Encoding $inputEncoding $inputFile -ErrorAction Stop
    # 1行目の先頭にBOM (U+FEFF) があれば除去
    if ($rawContent.Count -gt 0) {
        $rawContent[0] = $rawContent[0] -replace '^\xFEFF',''
    }
    $content = $rawContent
    Write-Host "[$inputEncoding] として読み込み成功" -ForegroundColor Green
} catch {
    Write-Host "[$inputEncoding] として読み込み失敗" -ForegroundColor Red
    exit 1
}

# --- 抽出処理 ---
$reStart = '^\s*<?\s*(?:No|NO|no)[\.\．]?\s*[0-9０-９]+(?:-[0-9０-９]+)?\s*.*?>?\s*$'
# $reEnd   = '^\s*[×◯]?\s*(OK|ＯＫ|NG|ＮＧ)\s*[:：]?.*$'
$reEnd   = '^[\s\t]*[×◯]?\s*(OK|ＯＫ|NG|ＮＧ)\s*[:：]?.*$'  # タブ対応版

$result = New-Object System.Collections.Generic.List[string]
$inBlock = $false
$firstLine = $null

foreach ($line in $content) {
    $line = $line.Trim()
    if (-not $inBlock) {
        if ($line -match $reStart) {
            $inBlock  = $true
            $firstLine = $line
        }
    }
    else {
        if ($line -match $reEnd) {
            $f = '"' + ($firstLine -replace '"','""') + '"'
            $l = '"' + ($line      -replace '"','""') + '"'
            $result.Add("$f,$l")
            $inBlock  = $false
            $firstLine = $null
        }
        elseif ($line -match $reStart) {
            $firstLine = $line
            $inBlock   = $true
        }
    }
}

# --- CSV 出力 (Shift-JIS固定) ---
$csvLines = New-Object System.Collections.Generic.List[string]
$csvLines.Add('"番号","判定"')  # ヘッダー
foreach ($row in $result) { $csvLines.Add($row) }

$csvLines | Out-File -Encoding Default $outputFile  # 日本語Excel向けにShift-JISで保存

Write-Host ("抽出件数: {0} → {1}" -f $result.Count, $outputFile) -ForegroundColor Green

# --- デバッグ出力 ---
if ($result.Count -eq 0) {
    Write-Host "条件に一致するブロックが見つかりませんでした。" -ForegroundColor Yellow
    Write-Host "? 先頭候補（番号行）サンプル ?" -ForegroundColor Yellow
    try {
        Select-String -Path $inputFile -Pattern $reStart -Encoding $inputEncoding -ErrorAction SilentlyContinue |
            Select-Object -First 5 | ForEach-Object { "  " + $_.Line } | Write-Host
    } catch {}
    Write-Host "? 末尾候補（判定行）サンプル ?" -ForegroundColor Yellow
    try {
        Select-String -Path $inputFile -Pattern $reEnd -Encoding $inputEncoding -ErrorAction SilentlyContinue |
            Select-Object -First 5 | ForEach-Object { "  " + $_.Line } | Write-Host
    } catch {}
}
