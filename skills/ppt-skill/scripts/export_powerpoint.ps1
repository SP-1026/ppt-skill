[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath
)

$ErrorActionPreference = "Stop"
$application = $null
$presentation = $null

try {
    $resolvedInput = (Resolve-Path -LiteralPath $InputPath).Path
    $resolvedOutput = [System.IO.Path]::GetFullPath($OutputPath)
    $application = New-Object -ComObject PowerPoint.Application
    $presentation = $application.Presentations.Open($resolvedInput, -1, 0, 0)
    $presentation.SaveAs($resolvedOutput, 32)
    if (-not (Test-Path -LiteralPath $resolvedOutput)) {
        throw "PowerPoint did not create the expected PDF: $resolvedOutput"
    }
}
finally {
    if ($null -ne $presentation) {
        $presentation.Close()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation)
    }
    if ($null -ne $application) {
        $application.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($application)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
