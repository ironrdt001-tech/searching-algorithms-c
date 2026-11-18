$pptxPath = "c:\Users\aryan\CrossDevice\POCO X6 5G\storage\Download\c project\project_presentation_fixed.pptx"
$outDir   = "c:\Users\aryan\CrossDevice\POCO X6 5G\storage\Download\c project\slide_renders_fixed"

if (!(Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue

$pres = $ppt.Presentations.Open($pptxPath, $false, $false, $true)
$total = $pres.Slides.Count
Write-Host "Exporting $total slides..."

for ($i = 1; $i -le $total; $i++) {
    $outFile = Join-Path $outDir ("slide_{0:D2}.png" -f $i)
    $pres.Slides($i).Export($outFile, "PNG", 1920, 1080)
    Write-Host "  [+] Slide $i / $total -> $outFile"
}

$pres.Close()
$ppt.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($pres) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt)  | Out-Null

Write-Host "`n[DONE] All $total slides exported to: $outDir"
