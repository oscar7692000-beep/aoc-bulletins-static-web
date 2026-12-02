# 法務部矯正署彰化監獄戒護業務查詢系統（第二版・純網頁免Python版）
# 116年起每月新增 Word (.doc/.docx) / 掃描公文 (.pdf/.jpg/.png) 只增不蓋累加匯入工具
# 完全使用 Windows 內建 PowerShell + Word + Windows 離線繁中 OCR，零 Python 依賴！

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$BaseDir = Split-Path -Parent $PSScriptRoot
$InboxDir = Join-Path $BaseDir "待匯入新宣達"
$ArchiveDir = Join-Path $InboxDir "已匯入封存"
$AttDir = Join-Path $BaseDir "attachments"
$CustomJsPath = Join-Path $BaseDir "custom-bulletins.js"

New-Item -ItemType Directory -Force -Path $InboxDir, $ArchiveDir, $AttDir | Out-Null

$Groups = @("安全督導組", "綜合規劃組", "教化輔導組", "後勤資源組", "矯正醫療組")

function Detect-Group([string]$filename, [string]$text) {
  foreach ($g in $Groups) {
    if ($filename.Contains($g) -or $text.Substring(0, [Math]::Min(250, $text.Length)).Contains($g)) {
      return $g
    }
  }
  return "安全督導組"
}

function Classify-Chapter([string]$text, [string]$group) {
  if ($text -match "督勤|督導查察|實彈射擊|機動勤務|矯正戰技|戰技手冊|有異狀|發病|囚情") { return "ch04" }
  if ($text -match "保外醫治|愛滋|HIV|健康照護|吸菸|戒菸|菸害") { return "ch08" }
  if ($text -match "施用毒品|和緩處遇|作息處遇") { return "ch02" }
  if ($text -match "修復式司法|性侵害|家庭聯絡|家庭聯繫|受刑人教育|高關懷家庭") { return "ch06" }
  if ($text -match "主、副食品|主副食品|副食品|進貨查驗") { return "ch07" }
  if ($text -match "死刑") { return "ch16" }
  if ($text -match "死亡|相驗|亡故") { return "ch15" }
  if ($text -match "假釋|假審會") { return "ch13" }
  if ($text -match "釋放|更刑|誤釋|更生保護") { return "ch14" }
  if ($text -match "陳情|申訴|訴狀|行政訴訟|國家賠償|監察院") { return "ch12" }
  if ($text -match "接見|通信|書信|家屬|懇親") { return "ch09" }
  if ($text -match "保管金|零用金|財物|保管") { return "ch10" }
  if ($text -match "違規|懲罰|獎勵|返家探視|賠償") { return "ch11" }
  if ($text -match "醫療|健保|傳染病|備用藥品|診間|衛生|自殺防治") { return "ch08" }
  if ($text -match "視同作業|職業訓練|職訓|勞作金|工場|作業") { return "ch05" }
  if ($text -match "教化|輔導|文康|書展|圖書|處遇課程") { return "ch06" }
  if ($text -match "給養|飲食|伙食|合作社|被服|服制") { return "ch07" }
  if ($text -match "入監|新收|收監|區隔調查") { return "ch02" }
  if ($text -match "舍房|獨居|跨性別|移監|外役監|遴選") { return "ch03" }
  if ($text -match "戒護|戒具|保護室|器械|警械|安檢|違禁品|毒品|手機|巡查|外醫") { return "ch04" }
  switch ($group) {
    "矯正醫療組" { return "ch08" }
    "教化輔導組" { return "ch06" }
    "後勤資源組" { return "ch07" }
    "安全督導組" { return "ch04" }
    default { return "ch01" }
  }
}

function Extract-DocNumbers([string]$text) {
  $matches = [regex]::Matches($text, "[\u4e00-\u9fff]{2,10}字第\s*\d{6,14}\s*號")
  $seen = New-Object System.Collections.Generic.HashSet[string]
  $out = New-Object System.Collections.Generic.List[string]
  foreach ($m in $matches) {
    $clean = ($m.Value -replace "\s+", "")
    if ($seen.Add($clean)) { $out.Add($clean) }
  }
  return ($out -join "、")
}

function Make-Title([string]$text) {
  $c = ($text -replace "\s+", " ").Trim()
  $first = ($c -split "[。；：\r\n]")[0].Trim()
  if ($first.Length -gt 46) { return $first.Substring(0, 45) + "…" }
  if (-not $first) { return "宣達事項" }
  return $first
}

function Split-TopItems([string]$cellText) {
  $t = ($cellText -replace "\r\n", "`n" -replace "\r", "`n" -replace "\a", "").Trim()
  if (-not $t -or $t -in @("無", "無。", "本月份無宣達事項", "本月無宣達事項", "（無）", "(無)", "-")) { return @() }
  $blocks = New-Object System.Collections.Generic.List[string]
  $curr = New-Object System.Collections.Generic.List[string]
  foreach ($line in ($t -split "`n")) {
    $s = $line.Trim()
    if (-not $s) { continue }
    if ($s -match "^[一二三四五六七八九十]{1,3}、\s*(.*)$") {
      if ($curr.Count -gt 0) { $blocks.Add(($curr -join "`n").Trim()) }
      $curr.Clear()
      $body = $Matches[1].Trim()
      if ($body) { $curr.Add($body) } else { $curr.Add($s) }
    } else {
      $curr.Add($s)
    }
  }
  if ($curr.Count -gt 0) { $blocks.Add(($curr -join "`n").Trim()) }
  return $blocks | Where-Object { $_ -and $_ -notin @("無", "無。") }
}

function Run-WinOcrImage([string]$imgPath) {
  try {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and $_.IsGenericMethod })[0]
    function Await-Op($op, $resType) {
      $task = $asTask.MakeGenericMethod($resType).Invoke($null, @($op))
      $task.Wait()
      return $task.Result
    }
    $lang = [Windows.Globalization.Language]::new("zh-Hant-TW")
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
    if (-not $engine) { $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }
    $file = Await-Op ([Windows.Storage.StorageFile]::GetFileFromPathAsync($imgPath)) ([Windows.Storage.StorageFile])
    $stream = Await-Op ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $decoder = Await-Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bmp = Await-Op ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $res = Await-Op ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
    $stream.Dispose()
    return $res.Text
  } catch {
    return ""
  }
}

function Run-WinOcrPdf([string]$pdfPath) {
  try {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and $_.IsGenericMethod })[0]
    $asTaskVoid = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and -not $_.IsGenericMethod })[0]
    function Await-Op($op, $resType) {
      $task = $asTask.MakeGenericMethod($resType).Invoke($null, @($op))
      $task.Wait()
      return $task.Result
    }
    $lang = [Windows.Globalization.Language]::new("zh-Hant-TW")
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
    if (-not $engine) { $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }
    $file = Await-Op ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdfPath)) ([Windows.Storage.StorageFile])
    $pdf = Await-Op ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
    $maxP = [Math]::Min([int]$pdf.PageCount, 8)
    $texts = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $maxP; $i++) {
      $page = $pdf.GetPage($i)
      $mem = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
      $t = $asTaskVoid.Invoke($null, @($page.RenderToStreamAsync($mem)))
      $t.Wait()
      $mem.Seek(0)
      $dec = Await-Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($mem)) ([Windows.Graphics.Imaging.BitmapDecoder])
      $bmp = Await-Op ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
      $res = Await-Op ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
      if ($res.Text) { $texts.Add("【第 $($i+1) 頁】`n$($res.Text)") }
      $mem.Dispose()
      $page.Dispose()
    }
    return ($texts -join "`n`n")
  } catch {
    return ""
  }
}

# 讀取既有 custom-bulletins.js
$existing = New-Object System.Collections.Generic.List[object]
if (Test-Path $CustomJsPath) {
  $rawJs = Get-Content $CustomJsPath -Raw -Encoding UTF8
  if ($rawJs -match "const\s+customItems\s*=\s*(\[[\s\S]*?\]);") {
    $parsedArr = $Matches[1] | ConvertFrom-Json
    foreach ($it in $parsedArr) { $existing.Add($it) }
  }
}

$seenKeys = New-Object System.Collections.Generic.HashSet[string]
$nextId = 100001
foreach ($it in $existing) {
  $snip = if ($it.content.Length -gt 50) { $it.content.Substring(0, 50) } else { $it.content }
  $null = $seenKeys.Add("$($it.group_name)|$($it.roc_year)|$($it.roc_month)|$snip")
  if ([int]$it.id -ge $nextId) { $nextId = [int]$it.id + 1 }
}

$files = Get-ChildItem $InboxDir -File | Where-Object {
  $_.Extension.ToLower() -in @(".doc", ".docx", ".pdf", ".png", ".jpg", ".jpeg") -and -not $_.Name.StartsWith("~$")
}

if (-not $files -or $files.Count -eq 0) {
  Write-Host "「待匯入新宣達/」資料夾內目前沒有新的 Word (.doc/.docx) 或掃描公文 (.pdf/.png/.jpg) 檔案。" -ForegroundColor Yellow
  exit 0
}

$word = $null
$added = 0
try {
  foreach ($f in $files) {
    $ext = $f.Extension.ToLower()
    $fileAdded = 0
    Write-Host "正在處理：$($f.Name) ..." -ForegroundColor Cyan

    if ($ext -in @(".doc", ".docx")) {
      if (-not $word) {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
      }
      $doc = $word.Documents.Open($f.FullName, $false, $true)
      try {
        $headerText = $f.Name
        if ($doc.Tables.Count -gt 0 -and $doc.Tables.Item(1).Rows.Count -gt 0) {
          $headerText += " " + ($doc.Tables.Item(1).Rows.Item(1).Cells.Item(1).Range.Text -replace "\a", "")
        }
        $group = Detect-Group $f.Name $headerText
        $fallbackY = 0; $fallbackM = 0
        if ($f.Name -match "(\d{2,3})\s*年\s*(\d{1,2})\s*月") {
          $fallbackY = [int]$Matches[1]; $fallbackM = [int]$Matches[2]
        }

        if ($doc.Tables.Count -gt 0) {
          foreach ($tbl in $doc.Tables) {
            for ($r = 1; $r -le $tbl.Rows.Count; $r++) {
              try {
                if ($tbl.Rows.Item($r).Cells.Count -lt 2) { continue }
                $ymRaw = ($tbl.Rows.Item($r).Cells.Item(1).Range.Text -replace "\a", "").Trim()
                $bodyRaw = ($tbl.Rows.Item($r).Cells.Item(2).Range.Text -replace "\a", "").Trim()
                if ($ymRaw -match "(\d{2,3})\s*年\s*(\d{1,2})\s*月") {
                  $yr = [int]$Matches[1]; $mo = [int]$Matches[2]
                  $items = Split-TopItems $bodyRaw
                  $idx = 0
                  foreach ($txt in $items) {
                    $idx++
                    $snip = if ($txt.Length -gt 50) { $txt.Substring(0, 50) } else { $txt }
                    $key = "$group|$yr|$mo|$snip"
                    if ($seenKeys.Add($key)) {
                      $existing.Add([ordered]@{
                        id = $nextId++; group_name = $group; roc_year = $yr; roc_month = $mo;
                        period_label = "${yr}年${mo}月"; item_no = "$idx";
                        chapter_id = (Classify-Chapter $txt $group);
                        title = (Make-Title $txt); content = $txt;
                        doc_numbers = (Extract-DocNumbers $txt); tags = "";
                        source_file = $f.Name; attachment_name = ""; attachment_path = "";
                        ocr_text = ""; attachments = @()
                      })
                      $added++; $fileAdded++
                    }
                  }
                }
              } catch { continue }
            }
          }
        }
      } finally {
        $doc.Close($false)
      }
      Write-Host "  [完成] Word 匯入新增 $fileAdded 筆" -ForegroundColor Green
    } else {
      # PDF 或圖片：跑 Windows 離線繁中 OCR 並複製至 attachments/
      $stamp = Get-Date -Format "yyyyMMdd_HHmmss"
      $storedName = "${stamp}_$($f.Name)"
      Copy-Item $f.FullName (Join-Path $AttDir $storedName) -Force
      $ocrText = if ($ext -eq ".pdf") { Run-WinOcrPdf $f.FullName } else { Run-WinOcrImage $f.FullName }
      if (-not $ocrText) { $ocrText = "（已掛載公文原檔，可於並排比對視窗檢視原件）" }
      $group = Detect-Group $f.Name $ocrText
      $yr = (Get-Date).Year - 1911; $mo = (Get-Date).Month
      if ($f.Name -match "(\d{2,3})\s*年\s*(\d{1,2})\s*月") { $yr = [int]$Matches[1]; $mo = [int]$Matches[2] }
      elseif ($ocrText -match "(\d{2,3})\s*年\s*(\d{1,2})\s*月") { $yr = [int]$Matches[1]; $mo = [int]$Matches[2] }
      $docNums = Extract-DocNumbers ($f.Name + " " + $ocrText)
      $title = Make-Title $ocrText
      if ($title -eq "宣達事項") { $title = $f.BaseName }
      $snip = if ($ocrText.Length -gt 50) { $ocrText.Substring(0, 50) } else { $ocrText }
      $key = "$group|$yr|$mo|$snip"
      if ($seenKeys.Add($key)) {
        $attObj = @([ordered]@{ id = $stamp; name = $f.Name; path = $storedName; ocr_text = $ocrText })
        $existing.Add([ordered]@{
          id = $nextId++; group_name = $group; roc_year = $yr; roc_month = $mo;
          period_label = "${yr}年${mo}月"; item_no = "1";
          chapter_id = (Classify-Chapter $ocrText $group);
          title = $title; content = $ocrText;
          doc_numbers = $docNums; tags = "";
          source_file = $f.Name; attachment_name = $f.Name; attachment_path = $storedName;
          ocr_text = $ocrText; attachments = $attObj
        })
        $added++; $fileAdded++
      }
      Write-Host "  [完成] 掃描公文 OCR 匯入新增 $fileAdded 筆（已存原件於 attachments/$storedName）" -ForegroundColor Green
    }

    Move-Item $f.FullName (Join-Path $ArchiveDir $f.Name) -Force
  }
} finally {
  if ($word) { $word.Quit() }
}

$json = ConvertTo-Json -InputObject @($existing) -Depth 6
$jsOut = @"
// 本檔存放「116年1月起每月新增匯入」的宣達事項（純網頁免Python累加檔，絕不覆蓋 bulletins-data.js 內 100-115年資料）
(function () {
  const customItems = $json;

  if (Array.isArray(window.STATIC_BULLETINS) && customItems.length) {
    const groupRank = { "安全督導組": 1, "綜合規劃組": 2, "教化輔導組": 3, "後勤資源組": 4, "矯正醫療組": 5 };
    const merged = customItems.concat(window.STATIC_BULLETINS);
    merged.sort((a, b) => {
      if ((b.roc_year || 0) !== (a.roc_year || 0)) return (b.roc_year || 0) - (a.roc_year || 0);
      if ((b.roc_month || 0) !== (a.roc_month || 0)) return (b.roc_month || 0) - (a.roc_month || 0);
      const ga = groupRank[a.group_name] || 9;
      const gb = groupRank[b.group_name] || 9;
      if (ga !== gb) return ga - gb;
      return (a.id || 0) - (b.id || 0);
    });
    window.STATIC_BULLETINS = merged;
  }
})();
"@
[System.IO.File]::WriteAllText($CustomJsPath, $jsOut, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "`n全部完成！本次新增 $added 筆，累計自訂月份資料共 $($existing.Count) 筆（100-115年基礎資料完整保留）。" -ForegroundColor Green
