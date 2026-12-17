param(
    [Parameter(Mandatory = $true)] [string] $DeckPath,
    [Parameter(Mandatory = $true)] [string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$archive = [IO.Compression.ZipFile]::OpenRead($DeckPath)
try {
    if (-not $archive.GetEntry('ppt/presentation.xml') -or $archive.GetEntry('ppt/vbaProject.bin')) {
        throw 'The file is not a macro-free PowerPoint presentation.'
    }
} finally {
    $archive.Dispose()
}

$powerPoint = [Type]::GetTypeFromProgID('PowerPoint.Application', $true)
$app = [Activator]::CreateInstance($powerPoint)
$presentation = $null
$previousSecurity = $app.AutomationSecurity
try {
    $app.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
    $presentation = $app.Presentations.Open($DeckPath, -1, 0, 0)
    $slideWidth = $presentation.PageSetup.SlideWidth
    $slideHeight = $presentation.PageSetup.SlideHeight
    $scale = 1920 / [Math]::Max($slideWidth, $slideHeight)
    $width = [int][Math]::Round($slideWidth * $scale)
    $height = [int][Math]::Round($slideHeight * $scale)
    $slides = $presentation.Slides

    for ($index = 1; $index -le $slides.Count; $index++) {
        $slide = $slides.Item($index)
        try {
            $slide.Export((Join-Path $OutputDirectory ('slide-{0:D5}.png' -f $index)), 'PNG', $width, $height)
        } finally {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($slide)
        }
    }
} finally {
    try {
        if ($presentation) { $presentation.Close() }
    } finally {
        $app.AutomationSecurity = $previousSecurity
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
}
