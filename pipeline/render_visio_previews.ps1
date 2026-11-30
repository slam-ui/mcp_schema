param(
    [Parameter(Mandatory = $true)] [string] $InputDirectory,
    [Parameter(Mandatory = $true)] [string] $OutputDirectory,
    [switch] $Overwrite
)

$ErrorActionPreference = 'Stop'
$inputPath = (Resolve-Path -LiteralPath $InputDirectory).Path
$outputPath = [System.IO.Path]::GetFullPath($OutputDirectory)
if (-not (Test-Path -LiteralPath $outputPath)) {
    New-Item -ItemType Directory -Path $outputPath -Force | Out-Null
}

$files = @(Get-ChildItem -LiteralPath $inputPath -Filter '*.vsdx' -File | Sort-Object Name)
if ($files.Count -eq 0) {
    throw "No VSDX files found in $inputPath"
}

$app = $null
$opened = $null
$rendered = 0
$skipped = 0
$errors = [System.Collections.Generic.List[string]]::new()
try {
    $app = New-Object -ComObject Visio.Application
    $app.Visible = $false
    foreach ($file in $files) {
        try {
            # visOpenRO = 2; no drawing is modified by the preview renderer.
            $opened = $app.Documents.OpenEx($file.FullName, 2)
            foreach ($page in $opened.Pages) {
                $safePage = [regex]::Replace($page.NameU, '[<>:"/\\|?* ]', '_')
                $preview = Join-Path $outputPath ($file.BaseName + '__' + $safePage + '.png')
                if ((Test-Path -LiteralPath $preview) -and -not $Overwrite) {
                    $skipped++
                    continue
                }
                $page.Export($preview)
                if (-not (Test-Path -LiteralPath $preview) -or (Get-Item -LiteralPath $preview).Length -eq 0) {
                    throw "Visio did not create a valid preview for $($file.Name), page $($page.NameU)"
                }
                $rendered++
            }
        }
        catch {
            $errors.Add("$($file.Name): $($_.Exception.Message)")
        }
        finally {
            if ($opened) {
                $opened.Close()
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($opened)
                $opened = $null
            }
        }
    }
}
finally {
    if ($app) {
        $app.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

[pscustomobject]@{
    input_directory = $inputPath
    output_directory = $outputPath
    files = $files.Count
    rendered_pages = $rendered
    skipped_existing = $skipped
    errors = @($errors)
} | ConvertTo-Json -Depth 4

if ($errors.Count -gt 0) { exit 1 }
