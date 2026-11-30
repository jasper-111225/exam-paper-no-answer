# Convert a legacy .doc exam paper to .docx using the installed Word (Windows COM).
# Required before docx_strip.py, which only reads .docx.
#
# Usage:
#   powershell -File doc_to_docx.ps1 -Input "exam.doc" -Output "exam.docx"

param(
    [Parameter(Mandatory = $true)][string]$Input,
    [Parameter(Mandatory = $true)][string]$Output
)

$word = New-Object -ComObject Word.Application
$word.Visible = $false
try {
    $doc = $word.Documents.Open($Input, $false, $true)
    $doc.SaveAs2($Output, 12)   # wdFormatXMLDocument
    $doc.Close($false)
    Write-Output "saved: $Output"
}
finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
