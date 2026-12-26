<#
.SYNOPSIS
Asks Publisher for the parts of its Design Gallery groups and bars for web navigation.

.DESCRIPTION
Writes designs.expected.json: for every design the tag, instance, left, top, width and height of
each part, from the corner of the group, and calendar.pub with two calendars. Publisher must not
be running, unless the caller passes its own instance.
#>
param(
	[string]$OutputDirectory = $PSScriptRoot,
	[string]$WorkDirectory = (Join-Path $env:PUBLIC "ole2-pub-fixtures/designs-$([guid]::NewGuid().ToString('N'))"),
	$Application
)
$ErrorActionPreference = 'Stop'
if (-not $Application -and (Get-Process MSPUB -ErrorAction SilentlyContinue)) { throw 'Close Publisher first.' }
New-Item -ItemType Directory -Force $WorkDirectory | Out-Null
$app = $Application ? $Application : (New-Object -ComObject Publisher.Application)
function Get-Parts($group) {
	$parts = @()
	foreach ($item in $group.GroupItems) {
		$place = foreach ($side in ($item.Left - $group.Left), ($item.Top - $group.Top), $item.Width, $item.Height) { [math]::Round($side, 2) }
		$parts += , (@($item.WizardTag, $item.WizardTagInstance) + $place)
	}
	return , $parts
}
$result = [ordered]@{ designs = [ordered]@{}; stretched = [ordered]@{}; bars = [ordered]@{} }
try {
	$document = $app.NewDocument()
	foreach ($kind in @(4, 10), @(49, 4), @(50, 3), @(52, 3), @(53, 1), @(60, 3)) {
		foreach ($size in 'designs', 'stretched') {
			$result[$size]["$($kind[0])"] = @(foreach ($design in 1..$kind[1]) {
				$page = $document.Pages.Add(1, $document.Pages.Count)
				$group = $size -eq 'designs' ? $page.Shapes.AddGroupWizard($kind[0], 50, 50, -1, -1, $design) : $page.Shapes.AddGroupWizard($kind[0], 50, 50, 300, 120, $design)
				@{ width = [math]::Round($group.Width, 2); height = [math]::Round($group.Height, 2); parts = (Get-Parts $group) }
			})
		}
	}
	$document.Close()
	$document = $app.NewDocument()
	$document.ConvertPublicationType(2)
	$sets = $document.WebNavigationBarSets
	foreach ($style in @('small', 1), @('large', 2)) {
		foreach ($chosen in $false, $true) {
			$result.bars["$($style[0])$($chosen ? 'Selected' : '')"] = @(foreach ($design in 1..26) {
				$page = $document.Pages.Add(1, $document.Pages.Count)
				$name = "$($style[0])$design$chosen"
				$set = $sets.AddSet($name, $design, $false)
				if ($chosen) { $null = $set.Links.Add('', 0, $page.PageID, 'Home') } else { $null = $set.Links.Add('http://example.com/', 0, 0, 'Home') }
				if ($style[1] -ne 1) { $set.ButtonStyle = $style[1] }
				$null = $page.Shapes.AddWebNavigationBar($name, 50, 50)
				, (Get-Parts $page.Shapes($page.Shapes.Count))
			})
		}
	}
	$document.Close()
	$document = $app.NewDocument()
	foreach ($design in 4, 12) {
		$calendar = $document.Pages(1).Shapes.AddGroupWizard(35, 50, 50 + 300 * [int]($design -eq 12), -1, -1, $design)
		$calendar.Name = "calendar $design"
	}
	$document.SaveAs((Join-Path $WorkDirectory 'calendar.pub'), 1)
	$document.Close()
	Copy-Item (Join-Path $WorkDirectory 'calendar.pub') $OutputDirectory
	$result | ConvertTo-Json -Depth 8 -Compress | Set-Content -Encoding utf8NoBOM (Join-Path $OutputDirectory 'designs.expected.json')
}
finally {
	if (-not $Application) { $app.Quit() }
	Remove-Item -Recurse -Force $WorkDirectory -Confirm:$false
}
