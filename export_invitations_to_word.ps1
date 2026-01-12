$htmlPath = "d:\project2569\speaker_invitation.html"
$docxPath = "d:\project2569\speaker_invitation.docx"

Write-Host "Starting export for Invitation Letters..."
Write-Host "Source: $htmlPath"
Write-Host "Destination: $docxPath"

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = [Microsoft.Office.Interop.Word.WdAlertLevel]::wdAlertsNone

    if (Test-Path $htmlPath) {
        $doc = $word.Documents.Open($htmlPath)
        $doc.SaveAs([ref]$docxPath, [ref]16) # 16 = wdFormatDocumentDefault (docx)
        $doc.Close()
        Write-Host "Successfully exported to: $docxPath"
    }
    else {
        Write-Error "Source file not found: $htmlPath"
    }
    
    $word.Quit()
}
catch {
    Write-Error "Export failed: $_"
    if ($word) { $word.Quit() }
}
