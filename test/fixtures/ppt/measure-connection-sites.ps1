# Measures the connection sites in connection-sites.json with PowerPoint 16: builds a
# deck of the listed shapes with this package (needs a built `dist`), attaches a
# connector to every site, and writes where it starts, as fractions of the frame.
# Usage: pwsh -STA -NoProfile -File measure-connection-sites.ps1 [json path]
param([string]$Path = (Join-Path $PSScriptRoot 'connection-sites.json'))
$ErrorActionPreference = 'Stop'
$cases = Get-Content -Raw $Path | ConvertFrom-Json -NoEnumerate
$deck = Join-Path ([IO.Path]::GetTempPath()) ("sites-" + [guid]::NewGuid().ToString('N') + '.ppt')
$dist = ([uri](Join-Path $PSScriptRoot '../../../dist/index.js')).AbsoluteUri
$build = @"
import { readFileSync, writeFileSync } from 'node:fs';
import { createPpt } from '$dist';
const document = createPpt();
let slide;
JSON.parse(readFileSync(process.argv[1], 'utf8')).forEach(([type, adjustments, width, height], index) => {
  if (index % 20 === 0) slide = document.addSlide();
  slide.addShape({ type, bounds: { x: 400, y: 400, width, height }, adjustments: adjustments.map((value) => value ?? undefined), name: 'S' + index });
});
writeFileSync(process.argv[2], document.serialize());
"@
node --input-type=module -e $build $Path $deck
if ($LASTEXITCODE) { throw 'The deck could not be built' }
$app = New-Object -ComObject PowerPoint.Application
try {
  $app.AutomationSecurity = 3
  $presentation = $app.Presentations.Open($deck, -1, 0, 0)
  $lines = foreach ($slide in $presentation.Slides) {
    $shapes = @($slide.Shapes | Where-Object { $_.Name -like 'S*' })
    $connector = $slide.Shapes.AddConnector(1, 0, 0, 710, 530)
    foreach ($shape in $shapes) {
      $case = $cases[[int]$shape.Name.Substring(1)]
      $sites = for ($site = 1; $site -le $shape.ConnectionSiteCount; $site++) {
        $connector.ConnectorFormat.BeginConnect($shape, $site)
        $x = $connector.Left; if ($connector.HorizontalFlip) { $x += $connector.Width }
        $y = $connector.Top; if ($connector.VerticalFlip) { $y += $connector.Height }
        , @([Math]::Round(($x - $shape.Left) / $shape.Width, 4), [Math]::Round(($y - $shape.Top) / $shape.Height, 4))
      }
      ConvertTo-Json -Compress -Depth 4 -InputObject @($case[0], @($case[1]), $case[2], $case[3], @($sites))
    }
  }
  $presentation.Saved = -1
  $presentation.Close()
  [IO.File]::WriteAllText($Path, "[`n" + ($lines -join ",`n") + "`n]`n")
} finally {
  $app.Quit()
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
  Remove-Item $deck -ErrorAction SilentlyContinue
}
