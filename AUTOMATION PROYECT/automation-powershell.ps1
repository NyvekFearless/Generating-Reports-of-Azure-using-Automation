param(
    [string]$EmailTo = "destinatario@contoso.com"
)

# 1. Login
Connect-AzAccount -Identity

# 2. Obtener plantilla desde Storage
$storageAcc = Get-AzStorageAccount -Name "storageNombre" -ResourceGroupName "rg-reportes"
$ctx = $storageAcc.Context

$templateFile = "ReporteDiario.docx"
$tempPath = Join-Path $env:TEMP $templateFile

Get-AzStorageBlobContent -Container "templates" -Blob $templateFile -Destination $tempPath -Context $ctx -Force

# 3. Reemplazar texto del Word
Add-Type -AssemblyName "DocumentFormat.OpenXml"
Add-Type -AssemblyName "WindowsBase"

function Replace-WordPlaceholders {
    param([string]$Path, [hashtable]$Map)

    $doc = [DocumentFormat.OpenXml.Packaging.WordprocessingDocument]::Open($Path, $true)
    $body = $doc.MainDocumentPart.Document.Body.InnerXml

    foreach ($k in $Map.Keys) {
        $placeholder = "{{$k}}"
        $body = $body.Replace($placeholder, $Map[$k])
    }

    $doc.MainDocumentPart.Document.Body.InnerXml = $body
    $doc.Save()
    $doc.Close()
}

# Datos dinámicos del reporte
$placeholders = @{
    "FECHA" = (Get-Date).ToString("dd/MM/yyyy")
    "NOMBRE" = "Reporte Automático"
    "VALOR1" = "123"
    "VALOR2" = "456"
}

Replace-WordPlaceholders -Path $tempPath -Map $placeholders

# 4. Convertir Word → PDF (usa LibreOffice integrado en Automation)
$pdfPath = "$env:TEMP\ReporteDiario.pdf"
& soffice --headless --convert-to pdf --outdir $env:TEMP $tempPath

# 5. Enviar por correo usando Graph API
Connect-MgGraph -Identity -Scopes "Mail.Send"

$message = @{
    Message = @{
        Subject = "Reporte diario"
        Body    = @{ ContentType = "HTML"; Content = "Adjunto el reporte del día." }
        ToRecipients = @(@{ EmailAddress = @{ Address = $EmailTo }})
        Attachments = @(
            @{
                "@odata.type" = "#microsoft.graph.fileAttachment"
                Name = "ReporteDiario.pdf"
                ContentBytes = [Convert]::ToBase64String([IO.File]::ReadAllBytes($pdfPath))
            }
        )
    }
    SaveToSentItems = "false"
}

Send-MgUserMessage -UserId "me" -BodyParameter $message