param(
    [Parameter(Mandatory=$true)][string]$Src,
    [Parameter(Mandatory=$true)][string]$Pdf
)

# 用本机 Word 导出 PDF 预览并输出页数（Windows）
$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($Src, $false, $true)
    $pages = $doc.ComputeStatistics(2)
    $doc.ExportAsFixedFormat($Pdf, 17)
    $doc.Close($false)
    Write-Output "pages=$pages"
    Write-Output "pdf=$Pdf"
} catch {
    Write-Error ("导出失败: " + $_.Exception.Message)
    exit 1
} finally {
    if ($word) {
        try { $word.Quit() } catch {}
    }
}
