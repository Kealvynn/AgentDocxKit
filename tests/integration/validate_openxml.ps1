param(
    [Parameter(Mandatory)][string]$Sdk,
    [Parameter(Mandatory)][string[]]$Documents
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName WindowsBase
$assembly = [Reflection.Assembly]::LoadFrom((Resolve-Path -LiteralPath $Sdk).Path)
Write-Output $assembly.FullName
$validator = [DocumentFormat.OpenXml.Validation.OpenXmlValidator]::new(
    [DocumentFormat.OpenXml.FileFormatVersions]::Office2013
)
$failed = $false
foreach ($path in $Documents) {
    $file = (Resolve-Path -LiteralPath $path).Path
    $doc = [DocumentFormat.OpenXml.Packaging.WordprocessingDocument]::Open($file, $false)
    try {
        $issues = @($validator.Validate($doc))
        Write-Output "$file ($($issues.Count) errors)"
        foreach ($issue in $issues) {
            $failed = $true
            Write-Output "$($issue.Part.Uri) $($issue.Path.XPath) $($issue.Description)"
        }
    }
    finally {
        $doc.Dispose()
    }
}
if ($failed) { exit 1 }
