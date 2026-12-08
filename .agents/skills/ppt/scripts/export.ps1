param(
    [Parameter(Mandatory)][string]$Pptx,
    [Parameter(Mandatory)][string]$Pdf,
    [Parameter(Mandatory)][int]$ExpectedPages
)
$ErrorActionPreference = 'Stop'
$owned = !(Get-Process POWERPNT -ErrorAction SilentlyContinue)
$powerPoint = $null
$deck = $null
try {
    $powerPoint = New-Object -ComObject PowerPoint.Application
    $deck = $powerPoint.Presentations.Open($Pptx, -1, 0, 0)
    if ($deck.Slides.Count -ne $ExpectedPages) {
        throw 'PowerPoint slide count differs from the built proposal.'
    }
    $deck.SaveAs($Pdf, 32)
} finally {
    if ($deck) { $deck.Close() }
    if ($powerPoint -and $owned -and $powerPoint.Presentations.Count -eq 0) {
        $powerPoint.Quit()
    }
}
