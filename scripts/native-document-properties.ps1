# Reads built-in and custom document properties through Word, Excel or PowerPoint,
# optionally saving a copy, to compare them with editOleDocumentProperties output.
param([Parameter(Mandatory)][ValidateSet('Word','Excel','PowerPoint')][string]$App,[Parameter(Mandatory)][string]$InputPath,[Parameter(Mandatory)][string]$OutputPath,[string]$SaveCopyPath)
$ErrorActionPreference='Stop'
$get=[Reflection.BindingFlags]::GetProperty
function Get-Member2($target,$name,$arguments){[System.__ComObject].InvokeMember($name,$get,$null,$target,$arguments)}
function Convert-Value($value){if($value -is [datetime]){$value.ToUniversalTime().ToString('o')}else{$value}}
$path=(Resolve-Path -LiteralPath $InputPath).Path
$office=New-Object -ComObject "$App.Application"
$document=$null
try{
    if($App -eq 'PowerPoint'){$office.DisplayAlerts=1}else{$office.Visible=$false;$office.DisplayAlerts=$(if($App -eq 'Word'){0}else{$false})}
    $office.AutomationSecurity=3
    $document=switch($App){
        'Excel'{$office.Workbooks.Open($path,0,$true)}
        'Word'{$office.Documents.Open($path,$false,$true,$false)}
        'PowerPoint'{$office.Presentations.Open($path,-1,0,0)}
    }
    $builtIn=[ordered]@{}
    foreach($name in 'Title','Subject','Author','Keywords','Comments','Category','Manager','Company','Creation Date'){
        try{$builtIn[$name]=Convert-Value (Get-Member2 (Get-Member2 $document.BuiltInDocumentProperties 'Item' @($name)) 'Value' $null)}catch{$builtIn[$name]=$null}
    }
    $properties=$document.CustomDocumentProperties
    $custom=@(for($i=1;$i -le (Get-Member2 $properties 'Count' $null);$i++){
        $item=Get-Member2 $properties 'Item' @($i)
        [ordered]@{name=Get-Member2 $item 'Name' $null;type=Get-Member2 $item 'Type' $null;value=Convert-Value (Get-Member2 $item 'Value' $null)}
    })
    [ordered]@{app=$App;builtIn=$builtIn;custom=$custom}|ConvertTo-Json -Depth 5|Set-Content -LiteralPath $OutputPath -Encoding utf8
    if($SaveCopyPath){
        $copy=[IO.Path]::GetFullPath($SaveCopyPath)
        if($App -eq 'Word'){$document.SaveAs2([string]$copy,0)}else{$document.SaveCopyAs($copy)}
    }
}finally{
    if($document){if($App -eq 'Excel'){$document.Close($false)}elseif($App -eq 'Word'){$document.Close(0)}else{$document.Close()}}
    # PowerPoint is single-instance: leave it running when someone else has a file open.
    if($App -eq 'Word'){$office.Quit(0)}elseif($App -ne 'PowerPoint' -or $office.Presentations.Count -eq 0){$office.Quit()}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($office)
}
