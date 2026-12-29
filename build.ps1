param([switch]$Verify)

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$metadata = Join-Path $env:WINDIR 'System32\WinMetadata'
$compiler = Join-Path $framework 'csc.exe'
$appName = 'dataMasking'
$output = Join-Path $root ($appName + '.exe')
$references = @(
    'System.dll', 'System.Core.dll', 'System.Data.dll', 'System.Drawing.dll', 'System.Xaml.dll',
    'System.Xml.dll', 'System.Xml.Linq.dll', 'System.IO.Compression.dll', 'Microsoft.CSharp.dll',
    'System.Runtime.dll', 'System.Runtime.WindowsRuntime.dll',
    'System.Runtime.InteropServices.WindowsRuntime.dll', 'System.ObjectModel.dll',
    'System.Collections.dll', 'System.Threading.Tasks.dll',
    'WPF\WindowsBase.dll', 'WPF\PresentationCore.dll', 'WPF\PresentationFramework.dll'
) | ForEach-Object { '/reference:' + (Join-Path $framework $_) }
$references += @('Windows.AI', 'Windows.Foundation', 'Windows.Globalization', 'Windows.Graphics', 'Windows.Media', 'Windows.Storage') |
    ForEach-Object { '/reference:' + (Join-Path $metadata ($_ + '.winmd')) }
$sources = @(Get-ChildItem -LiteralPath (Join-Path $root 'src') -Filter '*.cs' | ForEach-Object { $_.FullName })
$options = @('/nologo', '/target:winexe', '/platform:x64', '/optimize+', '/utf8output', '/codepage:65001',
    ('/win32icon:' + (Join-Path $root 'src\app.ico')),
    ('/win32manifest:' + (Join-Path $root 'src\app.manifest')),
    ('/resource:' + (Join-Path $root 'models\det.onnx') + ',digits.det.onnx'),
    ('/resource:' + (Join-Path $root 'models\rec.onnx') + ',digits.rec.onnx'),
    ('/resource:' + (Join-Path $root 'models\LICENSE.txt') + ',digits.LICENSE.txt'),
    ('/resource:' + (Join-Path $root 'src\Workbench.xaml') + ',Workbench.xaml'),
    ('/resource:' + (Join-Path $root 'src\Documents.xaml') + ',Documents.xaml'),
    ('/resource:' + (Join-Path $root 'src\Theme.xaml') + ',Theme.xaml'),
    ('/resource:' + (Join-Path $root 'docs\pdfium-licenses.zip') + ',pdfium-licenses.zip'),
    ('/resource:' + (Join-Path $root 'docs\dependencies.txt') + ',dependencies.txt'),
    ('/resource:' + (Join-Path $root 'src\Batch.xaml') + ',Batch.xaml'))
$testOptions = @()
foreach ($dll in (& (Join-Path $root 'restore-dependencies.ps1') -Checks:$Verify)) {
    if ([IO.Path]::GetFileName($dll) -eq 'pdfium.dll') {
        $options += '/resource:' + $dll + ',pdfium.x64'
    }
    elseif ([IO.Path]::GetFileName($dll) -eq 'ExcelDataReader.dll') {
        $options += '/resource:' + $dll + ',ExcelDataReader.dll'
        $references += '/reference:' + $dll
    }
    else {
        $testOptions += '/resource:' + $dll + ',' + [IO.Path]::GetFileName($dll)
        $testOptions += '/reference:' + $dll
    }
}
if ($Verify) {
    $probe = Join-Path ([IO.Path]::GetTempPath()) ('dataMasking-check-' + [Guid]::NewGuid().ToString('N') + '.exe')
    try {
        $checks = @(Get-ChildItem -LiteralPath (Join-Path $root 'tests') -Filter '*.cs' | ForEach-Object { $_.FullName })
        & $compiler @options @references @testOptions '/target:exe' '/main:dataMasking.Checks' ('/out:' + $probe) @sources @checks
        if ($LASTEXITCODE -ne 0) { throw 'Verification build failed.' }
        & $probe
        if ($LASTEXITCODE -ne 0) { throw 'Verification failed.' }
    }
    finally { if (Test-Path -LiteralPath $probe) { Remove-Item -LiteralPath $probe } }
}

# The compiler records the output filename in the executable's version information.
$stageDir = Join-Path $root ('.dataMasking-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($stageDir)
$staged = Join-Path $stageDir ($appName + '.exe')
try {
    & $compiler @options @references ('/out:' + $staged) @sources
    if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }
    if ([IO.File]::Exists($output)) {
        $previous = $output + '.' + [Guid]::NewGuid().ToString('N') + '.previous'
        try {
            [IO.File]::Replace($staged, $output, $previous)
        } catch {
            # Windows may keep an image section mapped while a previous session is open.
            # Only publish side by side if the exact executable is currently in use.
            $active = Get-Process -Name $appName -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $output }
            if (-not $active -or -not [IO.File]::Exists($staged)) { throw }
            try {
                [IO.File]::Move($output, $previous)
            } catch {
                $version = [Diagnostics.FileVersionInfo]::GetVersionInfo($staged).FileVersion
                $versioned = Join-Path $root ($appName + '-' + $version + '.exe')
                if ([IO.File]::Exists($versioned)) { [IO.File]::Replace($staged, $versioned, [System.Management.Automation.Language.NullString]::Value) }
                else { [IO.File]::Move($staged, $versioned) }
                Write-Output $versioned
                return
            }
            try { [IO.File]::Move($staged, $output) }
            catch { [IO.File]::Move($previous, $output); throw }
        }
        if ([IO.File]::Exists($previous)) {
            try { [IO.File]::Delete($previous) }
            catch { Write-Output ('Prior session image: ' + $previous) }
        }
    }
    else { [IO.File]::Move($staged, $output) }
    Write-Output $output
}
finally {
    if ([IO.File]::Exists($staged)) { [IO.File]::Delete($staged) }
    [IO.Directory]::Delete($stageDir)
}
