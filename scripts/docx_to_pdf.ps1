# Export a .docx exam paper to PDF using the installed Word (Windows COM).
# Used after docx_strip.py when a printable PDF version is required.
#
# Usage:
#   powershell -File docx_to_pdf.ps1 -Input "clean.docx" -Output "clean.pdf"

param(
    [Parameter(Mandatory = $true)][string]$Input,
    [Parameter(Mandatory = $true)][string]$Output
)

$word = New-Object -ComObject Word.Application
$word.Visible = $false
try {
    $doc = $word.Documents.Open($Input, $false, $true)
    $doc.SaveAs2($Output, 17)   # wdFormatPDF
    $doc.Close($false)
    Write-Output "saved: $Output"
}
finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
