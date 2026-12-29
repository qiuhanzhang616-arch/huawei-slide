param(
    [Parameter(Mandatory=$true)][string]$Deck,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [int]$Width=1280
)
$ErrorActionPreference='Stop'
$source=(Resolve-Path -LiteralPath $Deck).Path
if ([IO.Path]::GetExtension($source) -ne '.pptx') { throw 'Supply a local .pptx file.' }
$dir=(New-Item -ItemType Directory -Path $OutputDirectory -ErrorAction Stop).FullName
$office=$null
$pres=$null
try {
    $office=New-Object -ComObject PowerPoint.Application
    $exe=Join-Path $office.Path 'POWERPNT.EXE'
    if (!(Test-Path -LiteralPath $exe) -or (Get-Item -LiteralPath $exe).VersionInfo.CompanyName -ne 'Microsoft Corporation') {
        throw 'Microsoft Office PowerPoint required.'
    }
    Write-Output "$exe  $($office.Version)"
    $pres=$office.Presentations.Open($source,-1,0,0)
    $height=[int][Math]::Round($Width*$pres.PageSetup.SlideHeight/$pres.PageSetup.SlideWidth)
    $count=$pres.Slides.Count
    for ($i=1; $i -le $count; $i++) {
        $file=Join-Path $dir ("{0:00}.png" -f $i)
        $slide=$pres.Slides.Item($i)
        try { $slide.Export($file,'PNG',$Width,$height) }
        finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($slide) }
        if (!(Test-Path -LiteralPath $file)) { throw "Slide $i export failed" }
    }
    Write-Output "Exported $count slides to $dir"
} finally {
    if ($null -ne $pres) {
        $pres.Close()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres)
    }
    if ($null -ne $office) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($office) }
}
