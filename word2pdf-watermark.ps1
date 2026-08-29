# 常见文件转 PDF 并添加用途水印
param(
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$Files,

    [string]$Watermark = ""
)

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

function Show-Info([string]$Message) {
    Write-Host $Message
}

function Show-Warn([string]$Message) {
    Write-Host $Message -ForegroundColor Yellow
}

function Show-WatermarkDialog {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "用途水印"
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.ClientSize = New-Object System.Drawing.Size(470, 178)
    $form.Font = New-Object System.Drawing.Font("宋体", 10)
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.ShowInTaskbar = $true

    $label = New-Object System.Windows.Forms.Label
    $label.Text = "请输入水印文字（用途说明，会斜铺在每一页上）："
    $label.Location = New-Object System.Drawing.Point(18, 15)
    $label.AutoSize = $true

    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Text = "仅供内部使用，请勿外传"
    $textBox.Location = New-Object System.Drawing.Point(20, 54)
    $textBox.Size = New-Object System.Drawing.Size(430, 25)
    $textBox.SelectAll()

    $okButton = New-Object System.Windows.Forms.Button
    $okButton.Text = "确定"
    $okButton.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $okButton.Location = New-Object System.Drawing.Point(270, 112)
    $okButton.Size = New-Object System.Drawing.Size(82, 32)

    $cancelButton = New-Object System.Windows.Forms.Button
    $cancelButton.Text = "取消"
    $cancelButton.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $cancelButton.Location = New-Object System.Drawing.Point(368, 112)
    $cancelButton.Size = New-Object System.Drawing.Size(82, 32)

    $form.AcceptButton = $okButton
    $form.CancelButton = $cancelButton
    $form.Controls.Add($label)
    $form.Controls.Add($textBox)
    $form.Controls.Add($okButton)
    $form.Controls.Add($cancelButton)

    if ($form.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        return $null
    }

    $value = $textBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($value)) {
        return $null
    }

    return $value
}

function Get-InputKind([string]$Path) {
    $ext = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()

    switch ($ext) {
        ".doc" { return "word" }
        ".docx" { return "word" }
        ".docm" { return "word" }
        ".rtf" { return "word" }
        ".txt" { return "word" }
        ".htm" { return "word" }
        ".html" { return "word" }
        ".xls" { return "excel" }
        ".xlsx" { return "excel" }
        ".xlsm" { return "excel" }
        ".xlsb" { return "excel" }
        ".csv" { return "excel" }
        ".tsv" { return "excel" }
        ".ppt" { return "ppt" }
        ".pptx" { return "ppt" }
        ".pptm" { return "ppt" }
        ".pdf" { return "pdf" }
        ".jpg" { return "image" }
        ".jpeg" { return "image" }
        ".png" { return "image" }
        ".bmp" { return "image" }
        ".gif" { return "image" }
        ".tif" { return "image" }
        ".tiff" { return "image" }
        ".webp" { return "image" }
        default { return $null }
    }
}

function New-ComApp([string[]]$ProgIds) {
    foreach ($progId in $ProgIds) {
        try {
            return (New-Object -ComObject $progId)
        } catch {
            # 继续尝试下一个程序标识
        }
    }

    return $null
}

function Export-DocumentToPdf($Document, [string]$PdfPath) {
    try {
        $Document.ExportAsFixedFormat($PdfPath, 17)
        return
    } catch {}

    try {
        $Document.SaveAs2($PdfPath, 17)
        return
    } catch {}

    try {
        $Document.SaveAs($PdfPath, 17)
        return
    } catch {}

    throw "无法导出 PDF"
}

function Export-WorkbookToPdf($Workbook, [string]$PdfPath) {
    try {
        $Workbook.ExportAsFixedFormat(0, $PdfPath)
        return
    } catch {}

    try {
        $Workbook.ExportAsFixedFormat(0, $PdfPath, 0, $true, $false)
        return
    } catch {}

    throw "无法导出表格 PDF"
}

function Export-PresentationToPdf($Presentation, [string]$PdfPath) {
    try {
        $Presentation.SaveAs($PdfPath, 32)
        return
    } catch {}

    try {
        $Presentation.ExportAsFixedFormat($PdfPath, 2)
        return
    } catch {}

    throw "无法导出演示文稿 PDF"
}

function New-WatermarkPdfPath([string]$SourcePath) {
    $dir = [System.IO.Path]::GetDirectoryName($SourcePath)
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($SourcePath)
    return (Join-Path $dir ($stem + "_水印版.pdf"))
}

function Get-PythonExe {
    $candidates = @(
        "D:\RAINA-AGENT\mineru\.venv\Scripts\python.exe",
        "D:\RAINA-AGENT\mineru\.venv\Scripts\pythonw.exe"
    )

    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate) {
            return $candidate
        }
    }

    $pythonCmd = Get-Command python.exe -ErrorAction SilentlyContinue
    if ($pythonCmd) { return $pythonCmd.Source }

    $pyCmd = Get-Command py.exe -ErrorAction SilentlyContinue
    if ($pyCmd) { return $pyCmd.Source }

    return $null
}

function Invoke-PythonWatermark([string[]]$FileList, [string]$Text, [switch]$Overwrite) {
    $python = Get-PythonExe
    if ($null -eq $python) {
        Show-Warn "未找到图片/PDF 处理所需的 Python，请确认 D:\RAINA-AGENT\mineru\.venv 存在。"
        return @{ Ok = 0; Fail = $FileList.Count }
    }

    $helper = Join-Path $scriptDir "pdf_watermark.py"
    if (-not (Test-Path -LiteralPath $helper)) {
        Show-Warn "找不到图片/PDF 处理脚本：" + $helper
        return @{ Ok = 0; Fail = $FileList.Count }
    }

    $arguments = @("--watermark=" + $Text)
    if ($Overwrite) { $arguments += "--overwrite" }
    $raw = & $python $helper $arguments @FileList 2>&1
    $lines = @($raw | ForEach-Object { $_.ToString() })

    $ok = 0
    $fail = $FileList.Count
    foreach ($line in $lines) {
        if ($line -match '^RESULT_OK=([0-9]+)$') {
            $ok = [int]$Matches[1]
        } elseif ($line -match '^RESULT_FAIL=([0-9]+)$') {
            $fail = [int]$Matches[1]
        } elseif (-not [string]::IsNullOrWhiteSpace($line)) {
            Write-Host $line
        }
    }

    return @{ Ok = $ok; Fail = $fail }
}

function Convert-WordFile($Word, [string]$Path) {
    $doc = $Word.Documents.Open($Path, $false, $false, $false)
    try {
        $pdfPath = New-WatermarkPdfPath $Path
        Export-DocumentToPdf -Document $doc -PdfPath $pdfPath
        return $pdfPath
    } finally {
        if ($doc -ne $null) {
            try { $doc.Close(0) } catch {}
        }
    }
}

function Convert-ExcelFile($Excel, [string]$Path) {
    $workbook = $Excel.Workbooks.Open($Path)
    try {
        $pdfPath = New-WatermarkPdfPath $Path
        Export-WorkbookToPdf -Workbook $workbook -PdfPath $pdfPath
        return $pdfPath
    } finally {
        if ($workbook -ne $null) {
            try { $workbook.Close($false) } catch {}
        }
    }
}

function Convert-PresentationFile($PowerPoint, [string]$Path) {
    $presentation = $PowerPoint.Presentations.Open($Path, $true, $false, $false)
    try {
        $pdfPath = New-WatermarkPdfPath $Path
        Export-PresentationToPdf -Presentation $presentation -PdfPath $pdfPath
        return $pdfPath
    } finally {
        if ($presentation -ne $null) {
            try { $presentation.Close() } catch {}
        }
    }
}

$fileList = @()

if ($Files -and $Files.Count -gt 0) {
    foreach ($f in $Files) {
        $f = $f.Trim().Trim('"')
        if ([string]::IsNullOrWhiteSpace($f)) { continue }

        if (-not (Test-Path -LiteralPath $f)) {
            Show-Warn ("跳过（文件不存在）：" + $f)
            continue
        }

        $item = Get-Item -LiteralPath $f
        if ($item.PSIsContainer) { continue }

        if ($null -ne (Get-InputKind $item.FullName)) {
            $fileList += $item.FullName
        } else {
            Show-Warn ("跳过（暂不支持）：" + $item.Name)
        }
    }
}

if ($fileList.Count -eq 0) {
    Add-Type -AssemblyName System.Windows.Forms
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Filter = "常见文件|*.doc;*.docx;*.docm;*.rtf;*.txt;*.htm;*.html;*.pdf;*.xls;*.xlsx;*.xlsm;*.xlsb;*.csv;*.tsv;*.ppt;*.pptx;*.pptm;*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff;*.webp|所有文件 (*.*)|*.*"
    $dlg.Multiselect = $true
    $dlg.Title = "选择要转 PDF 并加水印的文件"

    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        Show-Info "已取消。"
        return
    }

    foreach ($n in $dlg.FileNames) { $fileList += $n }
}

if ($fileList.Count -eq 0) {
    Show-Warn "没有可处理的文件。"
    Start-Sleep -Seconds 2
    return
}

if ([string]::IsNullOrWhiteSpace($Watermark)) {
    $Watermark = Show-WatermarkDialog
}

if ([string]::IsNullOrWhiteSpace($Watermark)) {
    Show-Info "未输入水印文字，已取消。"
    return
}

$Watermark = $Watermark.Trim()

$wordFiles = @()
$excelFiles = @()
$pptFiles = @()
$pythonFiles = @()

foreach ($f in $fileList) {
    switch (Get-InputKind $f) {
        "word" { $wordFiles += $f }
        "excel" { $excelFiles += $f }
        "ppt" { $pptFiles += $f }
        "pdf" { $pythonFiles += $f }
        "image" { $pythonFiles += $f }
    }
}

$okCount = 0
$failCount = 0
$failures = @()
$convertedPdfFiles = @()

if ($wordFiles.Count -gt 0) {
    $word = New-ComApp @("Word.Application", "KWPS.Application", "wps.Application", "WPS.Application", "kwps.Application")
    if ($null -eq $word) {
        Show-Warn "未检测到可用的 Word 或 WPS 文字，Word 文件将跳过。"
        $failCount += $wordFiles.Count
        $failures += ($wordFiles | ForEach-Object { [System.IO.Path]::GetFileName($_) })
    } else {
        try { $word.Visible = $false } catch {}
        try { $word.DisplayAlerts = 0 } catch {}

        foreach ($f in $wordFiles) {
            $name = [System.IO.Path]::GetFileName($f)
            Write-Host ("处理中：" + $name)
            try {
                $pdfPath = Convert-WordFile -Word $word -Path $f
                Show-Info ("  已转档 -> " + $pdfPath)
                $convertedPdfFiles += $pdfPath
            } catch {
                Show-Warn ("  失败：" + $_.Exception.Message)
                $failCount++
                $failures += $name
            }
        }

        try { $word.Quit() } catch {}
    }
}

if ($excelFiles.Count -gt 0) {
    $excel = New-ComApp @("Excel.Application", "KET.Application", "et.Application", "ket.Application")
    if ($null -eq $excel) {
        Show-Warn "未检测到可用的 Excel 或 WPS 表格，表格文件将跳过。"
        $failCount += $excelFiles.Count
        $failures += ($excelFiles | ForEach-Object { [System.IO.Path]::GetFileName($_) })
    } else {
        try { $excel.Visible = $false } catch {}
        try { $excel.DisplayAlerts = 0 } catch {}

        foreach ($f in $excelFiles) {
            $name = [System.IO.Path]::GetFileName($f)
            Write-Host ("处理中：" + $name)
            try {
                $pdfPath = Convert-ExcelFile -Excel $excel -Path $f
                Show-Info ("  已转档 -> " + $pdfPath)
                $convertedPdfFiles += $pdfPath
            } catch {
                Show-Warn ("  失败：" + $_.Exception.Message)
                $failCount++
                $failures += $name
            }
        }

        try { $excel.Quit() } catch {}
    }
}

if ($pptFiles.Count -gt 0) {
    $ppt = New-ComApp @("PowerPoint.Application", "KPP.Application", "wpp.Application", "kpp.Application")
    if ($null -eq $ppt) {
        Show-Warn "未检测到可用的 PowerPoint 或 WPS 演示，演示文稿将跳过。"
        $failCount += $pptFiles.Count
        $failures += ($pptFiles | ForEach-Object { [System.IO.Path]::GetFileName($_) })
    } else {
        try { $ppt.Visible = 1 } catch {}

        foreach ($f in $pptFiles) {
            $name = [System.IO.Path]::GetFileName($f)
            Write-Host ("处理中：" + $name)
            try {
                $pdfPath = Convert-PresentationFile -PowerPoint $ppt -Path $f
                Show-Info ("  已转档 -> " + $pdfPath)
                $convertedPdfFiles += $pdfPath
            } catch {
                Show-Warn ("  失败：" + $_.Exception.Message)
                $failCount++
                $failures += $name
            }
        }

        try { $ppt.Quit() } catch {}
    }
}

if ($convertedPdfFiles.Count -gt 0) {
    Write-Host "正在为转档后的 PDF 添加水印..."
    $result = Invoke-PythonWatermark -FileList $convertedPdfFiles -Text $Watermark -Overwrite
    $okCount += $result.Ok
    $failCount += $result.Fail
    if ($result.Fail -gt 0) {
        $failures += "部分转档文件"
    }
}

if ($pythonFiles.Count -gt 0) {
    Write-Host "正在处理图片和 PDF 文件..."
    $result = Invoke-PythonWatermark -FileList $pythonFiles -Text $Watermark
    $okCount += $result.Ok
    $failCount += $result.Fail
    if ($result.Fail -gt 0) {
        $failures += "部分图片或 PDF 文件"
    }
}

$summary = "处理完成：成功 " + $okCount + " 个，失败 " + $failCount + " 个。"
if ($failCount -gt 0) {
    $summary += "`n失败文件：" + ($failures -join "、")
}

Write-Host ""
Show-Info $summary

try {
    Add-Type -AssemblyName System.Windows.Forms
    [void][System.Windows.Forms.MessageBox]::Show($summary, "转换完成", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
} catch {}
