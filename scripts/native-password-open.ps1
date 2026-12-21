# Opens protected files in Word, Excel or PowerPoint with a wrong and the right password, reports what
# each attempt sees, and optionally saves the opened file under the same password for a second look.
param([Parameter(Mandatory)][ValidateSet('Word','Excel','PowerPoint')][string]$App,[Parameter(Mandatory)][string[]]$InputPath,[Parameter(Mandatory)][string]$Password,[string]$SaveFolder)
$ErrorActionPreference='Stop'
$missing=[Type]::Missing
$get=[Reflection.BindingFlags]::GetProperty
function Get-Title($document){$item=[System.__ComObject].InvokeMember('Item',$get,$null,$document.BuiltInDocumentProperties,@('Title'));[System.__ComObject].InvokeMember('Value',$get,$null,$item,$null)}
$office=New-Object -ComObject "$App.Application"
try{
	if($App -eq 'PowerPoint'){$office.DisplayAlerts=1}else{$office.Visible=$false;$office.DisplayAlerts=$(if($App -eq 'Word'){0}else{$false})}
	$office.AutomationSecurity=3
	foreach($file in $InputPath){
		$path=(Resolve-Path -LiteralPath $file).Path;$name=Split-Path $path -Leaf
		foreach($attempt in 'Not-The-Password',$Password){
			$document=$null
			try{
				switch($App){
					'Excel'{
						$document=$office.Workbooks.Open($path,0,$true,$missing,$attempt)
						$seen=@(foreach($sheet in $document.Worksheets){"$($sheet.Name): $($office.WorksheetFunction.CountA($sheet.UsedRange)) cells, $($sheet.Comments.Count) comments, $($sheet.OLEObjects().Count) objects, $($sheet.PivotTables().Count) pivots"}) -join '; '
						$protected=$document.HasPassword
					}
					'Word'{
						$document=$office.Documents.Open($path,$false,$true,$false,$attempt)
						$seen="$($document.Paragraphs.Count) paragraphs, $($document.InlineShapes.Count) inline and $($document.Shapes.Count) floating shapes, first: $($document.Paragraphs.Item(1).Range.Text.Trim())"
						$protected=$document.HasPassword
					}
					'PowerPoint'{
						$document=$office.Presentations.Open("${path}::${attempt}::",-1,0,0)
						$seen="$($document.Slides.Count) slides, first: $($document.Slides.Item(1).Shapes.Item(1).TextFrame.TextRange.Text)"
						$protected=[bool]$document.Password
					}
				}
				"$name [$attempt] opened: $seen; title '$(Get-Title $document)'; protected $protected"
				if($SaveFolder -and $attempt -eq $Password){
					$copy=Join-Path ([IO.Path]::GetFullPath($SaveFolder)) "saved-$name"
					if($App -eq 'Word'){$document.SaveAs2([string]$copy,0)}elseif($App -eq 'Excel'){$document.SaveAs($copy,56)}else{$document.SaveAs($copy,1)}
				}
			}catch{"$name [$attempt] refused: $(($_.Exception.Message -replace '\s+',' ').Trim())"}
			finally{if($document){if($App -eq 'Excel'){$document.Close($false)}elseif($App -eq 'Word'){$document.Close(0)}else{$document.Close()}}}
		}
	}
}finally{
	# PowerPoint is single-instance: leave it running when someone else has a file open.
	if($App -eq 'Word'){$office.Quit(0)}elseif($App -ne 'PowerPoint' -or $office.Presentations.Count -eq 0){$office.Quit()}
	[void][Runtime.InteropServices.Marshal]::ReleaseComObject($office)
}
