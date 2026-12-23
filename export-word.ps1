param([Parameter(Mandatory=$true)][string]$Source,[Parameter(Mandatory=$true)][string]$Destination)
$ErrorActionPreference = "Stop"
# Convert a generated document locally. Keep other Word windows untouched.
$sourcePath = (Resolve-Path -LiteralPath $Source).Path
$targetPath = [System.IO.Path]::GetFullPath($Destination)
if ([System.IO.Path]::GetExtension($sourcePath) -ne ".docx" -or [System.IO.Path]::GetExtension($targetPath) -ne ".pdf") {
    throw "Expected a DOCX input and PDF output."
}
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $doc = $word.Documents.Open($sourcePath, $false, $true, $false)
    $doc.Repaginate()
    $doc.ExportAsFixedFormat($targetPath, 17)
} finally {
    if ($null -ne $doc) {
        $doc.Close([ref]0)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc)
    }
    if ($null -ne $word) {
        $word.Quit([ref]0)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
    }
}
