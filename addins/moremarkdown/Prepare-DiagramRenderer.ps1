param([Parameter(Mandatory)][string]$Destination)
$ErrorActionPreference = 'Stop'
$cache = [IO.Directory]::CreateDirectory((Join-Path $PSScriptRoot 'artifacts\renderer-cache')).FullName
$output = [IO.Directory]::CreateDirectory((Join-Path $Destination 'renderer')).FullName
$resvg = 'https://raw.githubusercontent.com/thx/resvg-js/v2.6.2'
# Recover exactly the published MIT-licensed Pele bundle used in Obsidian 1.15.1.
# The source bundle is the only member copied out of the Electron ASAR.
function Copy-PeleFromRelease([string]$To) {
    $localArchive = Join-Path $env:APPDATA 'obsidian\obsidian-1.15.1.asar'
    if (Test-Path -LiteralPath $localArchive -PathType Leaf) {
        $archive = [IO.File]::OpenRead($localArchive)
    } else {
        $download = Join-Path $cache (([guid]::NewGuid().ToString('N')) + '.gz')
        $archive = New-Object IO.MemoryStream
        try {
            $uri = 'https://github.com/obsidianmd/obsidian-releases/releases/download/v1.15.1/obsidian-1.15.1.asar.gz'
            Invoke-WebRequest -UseBasicParsing -Uri $uri -OutFile $download
            if ((Get-FileHash -LiteralPath $download).Hash -ne '3F6808C14204063349D5A7A59B9F2F637958063FA85EEEBE767E13E06D314C0F') { throw 'Unexpected Obsidian release digest.' }
            $inputFile = [IO.File]::OpenRead($download)
            try {
                $gzip = New-Object IO.Compression.GzipStream($inputFile, [IO.Compression.CompressionMode]::Decompress)
                try { $gzip.CopyTo($archive) } finally { $gzip.Dispose() }
            } finally { $inputFile.Dispose() }
            $archive.Position = 0
        } finally { if (Test-Path -LiteralPath $download) { Remove-Item -LiteralPath $download } }
    }
    try {
        $reader = New-Object IO.BinaryReader($archive)
        $archive.Position = 4
        $headerSize = $reader.ReadUInt32()
        $archive.Position = 12
        $jsonSize = $reader.ReadUInt32()
        $header = [Text.Encoding]::UTF8.GetString($reader.ReadBytes($jsonSize)) | ConvertFrom-Json
        $entry = $header.files.lib.files.'pele.min.js'
        if (!$entry -or [int]$entry.size -ne 733670) { throw 'The pinned Pele bundle is missing from the archive.' }
        $archive.Position = 8 + [long]$headerSize + [long]$entry.offset
        [IO.File]::WriteAllBytes($To, $reader.ReadBytes([int]$entry.size))
    } finally { $archive.Dispose() }
}
$dependencies = @(
    @('pele.js', '', '0B0A46C57A5A6971670C09F5EC4066705BD78505F90FD11ADF6260325EFA0910'),
    @('pele-LICENSE.txt', 'https://raw.githubusercontent.com/obsidianmd/pele/3a2f075ee0c3d914f0fad3545fc0f193693975ac/LICENSE', '311BCCC30DE6F7B9CBFB64232BB0C911CCB2191ABE316550813AE25B2C7925B9'),
    @('resvg.cjs', "$resvg/wasm/index.js", '0C1CD17C478A10AD891B147808C4F27B1023216F7726C49528C22C310C83EE6C'),
    @('resvg.wasm', "$resvg/wasm/index_bg.wasm", 'F757FFE05209651FEF04CB456BBE42C3DEFC71738B2AA6754A76EDE9E4D6840D'),
    @('resvg-LICENSE.txt', "$resvg/LICENSE", '4B89D4518BD135AB4EE154A7BCE722246B57A98C3D7EFC1A09409898160C2BD1')
)
foreach ($dependency in $dependencies) {
    $name, $uri, $hash = $dependency
    $path = Join-Path $cache $name
    if (!(Test-Path -LiteralPath $path -PathType Leaf)) {
        $download = Join-Path $cache (([guid]::NewGuid().ToString('N')) + '.tmp')
        try {
            if ($name -eq 'pele.js') { Copy-PeleFromRelease $download }
            else { Invoke-WebRequest -UseBasicParsing -Uri $uri -OutFile $download }
            if ((Get-FileHash -LiteralPath $download).Hash -ne $hash) { throw "Unexpected digest for $name." }
            try { [IO.File]::Move($download, $path) }
            catch [IO.IOException] { if (!(Test-Path -LiteralPath $path -PathType Leaf)) { throw } }
        } finally { if (Test-Path -LiteralPath $download) { Remove-Item -LiteralPath $download } }
    }
    if ((Get-FileHash -LiteralPath $path).Hash -ne $hash) { throw "Unexpected digest for cached $name." }
    Copy-Item -LiteralPath $path -Destination (Join-Path $output $name) -Force
}
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'render.cjs') -Destination $output -Force
