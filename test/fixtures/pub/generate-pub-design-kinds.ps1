<#
.SYNOPSIS
Asks Publisher how the attention getters, accents, borders, bars, quotes, sidebars, captions and
web buttons of its Design Gallery look.

.DESCRIPTION
Writes design-kinds.expected.json: every design at 250 by 170 points in another colour scheme than
the one of a new publication, which is neither the size nor the colours the layouts of this package
were measured at. A part is its tag and instance, its place from the corner of the group, its
turn, fill colour, line width and line colour, and for a text its font, fit, vertical alignment and
direction. A design that Publisher does not make by automation is null. Pictures are not written.
Publisher must not be running, unless the caller passes its own instance.
#>
param(
	[string]$OutputDirectory = $PSScriptRoot,
	[string]$WorkDirectory,
	$Application
)
$ErrorActionPreference = 'Stop'
if (-not $Application -and (Get-Process MSPUB -ErrorAction SilentlyContinue)) { throw 'Close Publisher first.' }
$app = $Application ? $Application : (New-Object -ComObject Publisher.Application)
function Get-Hex($color) { $value = $color.RGB; '{0:X2}{1:X2}{2:X2}' -f ($value -band 255), (($value -shr 8) -band 255), (($value -shr 16) -band 255) }
$line = 9; $web = 103, 104, 133
$result = [ordered]@{ width = 250; height = 170; scheme = @(); designs = [ordered]@{} }
try {
	foreach ($kind in @(61, 36), @(66, 1), @(103, 15), @(104, 15), @(107, 34), @(108, 34), @(109, 36), @(133, 10), @(150, 5), @(151, 5), @(152, 3), @(153, 3), @(154, 11), @(155, 6)) {
		$document = $app.NewDocument()
		if ($kind[0] -in $web) { $document.ConvertPublicationType(2) }
		$document.ColorScheme = $app.ColorSchemes.Item(20)
		$result.scheme = @(foreach ($i in 1..8) { Get-Hex $document.ColorScheme.Colors($i) })
		$result.designs["$($kind[0])"] = @(foreach ($design in 1..$kind[1]) {
			$page = $document.Pages.Add(1, $document.Pages.Count)
			try { $group = $page.Shapes.AddGroupWizard($kind[0], 50, 50, 250, 170, $design) } catch { $null; continue }
			$parts = @()
			foreach ($item in $group.GroupItems) {
				$place = foreach ($side in ($item.Left - $group.Left), ($item.Top - $group.Top), $item.Width, $item.Height) { [math]::Round($side, 2) }
				$part = @($item.WizardTag, $item.WizardTagInstance) + $place
				$part += [math]::Round($item.Rotation, 1)
				$part += $item.Type -ne $line -and $item.Fill.Visible ? (Get-Hex $item.Fill.ForeColor) : ''
				$part += $item.Line.Visible ? @([math]::Round($item.Line.Weight, 2), (Get-Hex $item.Line.ForeColor)) : @(0, '')
				if ($item.HasTextFrame -and $item.TextFrame.HasText) { $frame = $item.TextFrame; $part += $frame.TextRange.Paragraphs(1).Font.Name, $frame.AutoFitText, $frame.VerticalTextAlignment, $frame.Orientation }
				$parts += , $part
			}
			, $parts
		})
		$document.Close()
	}
	"$($result | ConvertTo-Json -Depth 8 -Compress)`n" | Set-Content -NoNewline -Encoding utf8NoBOM (Join-Path $OutputDirectory 'design-kinds.expected.json')
}
finally {
	if (-not $Application) { $app.Quit() }
}
