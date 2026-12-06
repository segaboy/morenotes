[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$BuildDirectory,
    [Parameter(Mandatory)][ValidateSet('Dev','Stable')][string]$Channel,
    [string]$FeedDirectory = 'C:\Repos\MoreNotesBuilds',
    [string]$PublisherKey
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
if (!$PublisherKey) { $PublisherKey = Join-Path $root 'artifacts\distribution\publisher\signing.dpapi' }
$build = (Resolve-Path -LiteralPath $BuildDirectory).Path
$exe = Join-Path $build 'MoreNotesSetup.exe'
& (Join-Path $build 'Publisher.exe') publish $PublisherKey ([IO.Path]::GetFullPath($FeedDirectory)) $Channel $exe
if ($LASTEXITCODE) { throw 'Release publication failed.' }

