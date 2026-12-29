param([switch]$Checks)
# Only the verification build needs the independent managed PDF parser.
$packages = @(
    @('exceldatareader', '3.9.0', 'A59DF6B86A01CF67E45A6680F288A6CCC91B5A473232F76F00CB5104DAA1543B'),
    @('bblanchon.pdfium.win32', '162.0.8230', '2830B386DA622DF8CBE96AF09AD9B9C30EDC6B4E4F58E1D6436FE8F4F8E97694'),
    @('pdfpig', '0.1.16', 'D67171846EA8C28F50359137065FEC4514266D7A32B23EAE6C5F2EBED8FFCFC4'),
    @('microsoft.bcl.hashcode', '6.0.0', 'F3B9B2BAB0BF8CC717D5FDF6D7AEE3EC54E36D9E85BD41347ACAE161319CBD6B'),
    @('system.memory', '4.6.0', '3A10042B350CE9E11A1FDF4370668CCF6A452C6FEAFCDE0A556AAA881614385A'),
    @('system.buffers', '4.6.0', '736425805075E8895F066B3960BB1308543F41E2A84BAA61D5AF6675192AFC97'),
    @('system.numerics.vectors', '4.6.0', '7CA4B7B964361E647AF6F3610C7A8F2D834EB77AA98E25903976431EF444D475'),
    @('system.runtime.compilerservices.unsafe', '6.1.0', '372AAAA51707BA6CD2C69B2044382E0F9486C1D50D1C16E8D0E39DCCB4C8CC25')
)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$cache = Join-Path $PSScriptRoot '.dataMasking-packages'
[void][IO.Directory]::CreateDirectory($cache)
foreach ($package in $packages) {
    $name, $version, $hash = $package
    if (-not $Checks -and $name -notin @('bblanchon.pdfium.win32', 'exceldatareader')) { continue }
    $leaf = "$name.$version.nupkg"
    $path = Join-Path $cache $leaf
    if (-not [IO.File]::Exists($path)) {
        $url = "https://api.nuget.org/v3-flatcontainer/$name/$version/$leaf"
        $temp = $path + '.' + [Guid]::NewGuid().ToString('N')
        try {
            Invoke-WebRequest -Uri $url -UseBasicParsing -OutFile $temp
            if ((Get-FileHash -LiteralPath $temp -Algorithm SHA256).Hash -ne $hash) { throw "Invalid package: $leaf" }
            [IO.File]::Move($temp, $path)
        }
        finally { if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) } }
    }
    if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $hash) { throw "Invalid package: $leaf" }
    $framework = if ($name -eq 'pdfpig') { 'net471' } else { 'net462' }
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        if ($name -eq 'bblanchon.pdfium.win32') {
            $entry = $zip.GetEntry('runtimes/win-x64/native/pdfium.dll')
            $dll = Join-Path $cache 'pdfium.dll'
            [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $dll, $true)
            $dll
            continue
        }
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName -notlike "lib/$framework/*.dll" -or $entry.Name -match '\.(Package|DocumentLayoutAnalysis)\.dll$') { continue }
            $dll = Join-Path $cache $entry.Name
            [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $dll, $true)
            $dll
        }
    }
    finally { $zip.Dispose() }
}
