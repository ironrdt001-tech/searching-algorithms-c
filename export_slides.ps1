$pptxPath = (Resolve-Path "project_presentation_v2.pptx").Path
$outDir = Join-Path (Get-Location) "slide_renders"
if (!(Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

$ppt = New-Object -ComObject PowerPoint.Application
$pres = $ppt.Presentations.Open($pptxPath, [Microsoft.Office.Core.MsoTriState]::msoTrue, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse)

Write-Host "Exporting slides to PNG..."
for ($i = 1; $i -le $pres.Slides.Count; $i++) {
    $imgPath = Join-Path $outDir ("slide_{0:D2}.png" -f $i)
    $pres.Slides.Item($i).Export($imgPath, "PNG", 1920, 1080)
}
$pres.Close()
$ppt.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
Write-Host "Export complete. Total slides exported:" (Get-ChildItem $outDir -Filter *.png).Count
