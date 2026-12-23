param(
  [Parameter(Mandatory = $true)][string]$Source,
  [Parameter(Mandatory = $true)][string]$Destination,
  [string]$Root = ''
)

$ErrorActionPreference = 'Stop'
$sourcePath = (Resolve-Path -LiteralPath $Source).Path.TrimEnd('\')
$destinationPath = [IO.Path]::GetFullPath($Destination)
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$archive = [IO.Compression.ZipFile]::Open($destinationPath, [IO.Compression.ZipArchiveMode]::Create)
try {
  $prefix = if ([string]::IsNullOrEmpty($Root)) { '' } else { $Root.TrimEnd('\') + '/' }
  Get-ChildItem -LiteralPath $sourcePath -Recurse -File | ForEach-Object {
    $relative = $_.FullName.Substring($sourcePath.Length + 1).Replace('\', '/')
    [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, $_.FullName, $prefix + $relative, [IO.Compression.CompressionLevel]::Optimal) | Out-Null
  }
} finally {
  $archive.Dispose()
}
