param(
    [Parameter(Mandatory=$true)][string]$Deck,
    [Parameter(Mandatory=$true)][string]$Pdf,
    [Parameter(Mandatory=$true)][string]$PreviewDir
)

$ErrorActionPreference = 'Stop'
$powerpoint = $null
$presentation = $null
try {
    $powerpoint = New-Object -ComObject PowerPoint.Application
    $presentation = $powerpoint.Presentations.Open($Deck, $true, $false, $false)
    $presentation.SaveAs($Pdf, 32)
    $exportWidth = 1920
    $exportHeight = [int][Math]::Round($exportWidth * $presentation.PageSetup.SlideHeight / $presentation.PageSetup.SlideWidth)
    $presentation.Export($PreviewDir, 'PNG', $exportWidth, $exportHeight)
    Write-Output 'PowerPoint PDF and PNG export completed.'
} finally {
    if ($presentation -ne $null) { $presentation.Close() }
    if ($powerpoint -ne $null) { $powerpoint.Quit() }
}
