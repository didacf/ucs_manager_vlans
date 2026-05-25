$errorsRef = [ref] $null
$scripts = @('Remove-UCS-VLANs.ps1','Deploy-UCS-VLANs.ps1')
$fail = $false
foreach ($s in $scripts) {
    $errorsRef.Value = $null
    [System.Management.Automation.Language.Parser]::ParseFile($s,[ref]$errorsRef,[ref]$null) | Out-Null
    if ($errorsRef.Value) {
        Write-Output "SYNTAX ERRORS in ${s}:"
        $errorsRef.Value | ForEach-Object { Write-Output " - $($_.Message) (Line $($_.Extent.StartLineNumber))" }
        $fail = $true
    }
    else {
        Write-Output "${s}: OK"
    }
}
if ($fail) { exit 2 } else { exit 0 }