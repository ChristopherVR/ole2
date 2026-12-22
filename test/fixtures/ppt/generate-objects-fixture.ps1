param([string]$OutputDirectory = $PSScriptRoot)
# Repository-owned synthetic content only; requires desktop PowerPoint, STA and a built dist:
# pwsh -STA -NoProfile -File test/fixtures/ppt/generate-objects-fixture.ps1
# A packaged file, an embedded and a linked sound, and main and interactive animation
# sequences. PowerPoint records full source paths, so they are replaced with neutral
# ones between two PowerPoint saves.
$ErrorActionPreference = 'Stop'
$out = [IO.Path]::GetFullPath($OutputDirectory)
[void][IO.Directory]::CreateDirectory($out)
if (@(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count) { throw 'PowerPoint already running' }
$work = Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($work)
$app = $null
$deck = $null
try {
    [IO.File]::WriteAllText("$work\note.txt", 'Packaged text')
    $rate = 8000
    $size = 4000
    $wave = [IO.MemoryStream]::new()
    $w = [IO.BinaryWriter]::new($wave)
    $ascii = [Text.Encoding]::ASCII
    $w.Write($ascii.GetBytes('RIFF')); $w.Write([int](36 + $size)); $w.Write($ascii.GetBytes('WAVEfmt '))
    $w.Write([int]16); $w.Write([int16]1); $w.Write([int16]1); $w.Write([int]$rate); $w.Write([int]$rate); $w.Write([int16]1); $w.Write([int16]8)
    $w.Write($ascii.GetBytes('data')); $w.Write([int]$size)
    for ($i = 0; $i -lt $size; $i++) { $w.Write([byte](128 + [math]::Round(40 * [math]::Sin($i * 0.9)))) }
    [IO.File]::WriteAllBytes("$work\tone.wav", $wave.ToArray())

    $app = New-Object -ComObject PowerPoint.Application
    $app.AutomationSecurity = 3
    $app.DisplayAlerts = 1
    $deck = $app.Presentations.Add(0)
    $deck.PageSetup.SlideWidth = 720
    $deck.PageSetup.SlideHeight = 540

    $s1 = $deck.Slides.Add(1, 12)
    $file = $s1.Shapes.AddOLEObject(40, 40, 200, 150, '', "$work\note.txt", 0, '', 0, '', 0); $file.Name = 'File'

    $s2 = $deck.Slides.Add(2, 12)
    $sound = $s2.Shapes.AddMediaObject2("$work\tone.wav", 0, -1, 40, 40, 60, 60); $sound.Name = 'Sound'
    $link = $s2.Shapes.AddMediaObject2("$work\tone.wav", -1, 0, 140, 40, 60, 60); $link.Name = 'LinkedSound'

    $s3 = $deck.Slides.Add(3, 12)
    $a = $s3.Shapes.AddShape(1, 60, 60, 120, 60); $a.Name = 'Box'
    $b = $s3.Shapes.AddShape(9, 260, 60, 120, 60); $b.Name = 'Trigger'
    [void]$s3.TimeLine.MainSequence.AddEffect($a, 10, 0, 1) # msoAnimEffectFade, on click
    [void]$s3.TimeLine.MainSequence.AddEffect($a, 61, 0, 3) # msoAnimEffectSpin, after previous
    $seq = $s3.TimeLine.InteractiveSequences.Add()
    [void]$seq.AddTriggerEffect($a, 59, 4, $b) # msoAnimEffectGrowShrink, on shape click

    $deck.RemoveDocumentInformation(99)
    # Saved straight to the binary format, new media can lack its data.
    $deck.SaveCopyAs("$work\raw.pptx", 24, 0)
    $deck.Close(); $deck = $null
    $deck = $app.Presentations.Open("$work\raw.pptx", -1, 0, 0)
    $deck.SaveCopyAs("$work\raw.ppt", 1, 0)
    $deck.Close(); $deck = $null

    $dist = [Uri]::new([IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\..\..\dist\index.js'))).AbsoluteUri
    $code = @'
import { readFileSync, writeFileSync } from 'node:fs';
const [dist, input, output] = process.argv.slice(1);
const { parsePpt } = await import(dist);
const deck = parsePpt(new Uint8Array(readFileSync(input)), { ooxmlMirror: 'discard' });
deck.slides[0].objects[0].replace(new TextEncoder().encode('Packaged text'), { name: 'note.txt' });
deck.slides[1].objects[1].path = 'C:\\media\\tone.wav';
deck.compact();
writeFileSync(output, deck.serialize());
'@
    & node --input-type=module -e $code $dist "$work\raw.ppt" "$work\neutral.ppt"
    if ($LASTEXITCODE) { throw 'Could not replace the source paths' }
    $deck = $app.Presentations.Open("$work\neutral.ppt", -1, 0, 0)
    $deck.SaveCopyAs((Join-Path $out 'objects.ppt'), 1, 0)
    Write-Output (Join-Path $out 'objects.ppt')
}
finally {
    try { if ($null -ne $deck) { $deck.Close() } }
    finally {
        if ($null -ne $app) { $app.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    }
}
