<#
.SYNOPSIS
Makes the publications that read-design-gallery.ts writes design-gallery.expected.json from.

.DESCRIPTION
One publication for each kind of Design Gallery object, with every design on a page of its own at
430 by 260 points in another colour scheme than the one of a new publication. That is neither the
size nor the colours the layouts of this package were measured at. They hold pictures of the
gallery, so they stay in the work directory and are not part of the repository. Then run
`bun read-design-gallery.ts <work directory>`. Publisher must not be running.
Forms get two publications: once one has about 256 texts, Publisher no longer lets new ones fit.
#>
param([Parameter(Mandatory)][string]$WorkDirectory)
$ErrorActionPreference = 'Stop'
if (Get-Process MSPUB -ErrorAction SilentlyContinue) { throw 'Close Publisher first.' }
$app = New-Object -ComObject Publisher.Application
$web = 102, 103, 104, 133
try {
	foreach ($kind in @(68, 6), @(105, 34), @(106, 34), @(79, 6, 1), @(79, 12, 7), @(102, 45), @(77, 48), @(35, 48), @(103, 16), @(104, 16), @(107, 34), @(108, 34), @(109, 36), @(133, 10), @(153, 3)) {
		$document = $app.NewDocument()
		if ($kind[0] -in $web) { $document.ConvertPublicationType(2) }
		$document.ColorScheme = $app.ColorSchemes.Item(9)
		$first = if ($kind.Count -gt 2) { $kind[2] } else { 1 }
		foreach ($design in $first..$kind[1]) {
			$page = $document.Pages.Add(1, $document.Pages.Count)
			# Publisher has no design with some of the numbers.
			try { [void]$page.Shapes.AddGroupWizard($kind[0], 50, 50, 430, 260, $design) } catch { }
		}
		$document.SaveAs((Join-Path $WorkDirectory "gallery-$($kind[0])$(if ($first -gt 1) { '-2' }).pub"))
		$document.Close()
	}
}
finally {
	$app.Quit()
}
