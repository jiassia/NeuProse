param([switch]$KeepOutput, [string]$HelperOutputDirectory = (Join-Path (Split-Path -Parent $PSScriptRoot) 'out\probe'))
$ErrorActionPreference = 'Stop'
$sandboxSource = Split-Path -Parent $PSScriptRoot
$helper = & (Join-Path $sandboxSource 'build.ps1') -OutputDirectory $HelperOutputDirectory
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$base = Join-Path $sandboxSource ('out\longpath\' + [guid]::NewGuid().ToString('N'))
# The toolchain seal must exceed MAX_PATH independently of the nested TeX entry.
$padding = [Math]::Max(0, 180 - $base.Length - 6)
$root = Join-Path $base ('root-' + ('x' * $padding))
$work = Join-Path $root 'builds\long'
$other = Join-Path $root 'builds\other'
$toolchain = Join-Path $root 'toolchains\snapshot'
$binaries = Join-Path $toolchain 'bin\windows'
$outside = Join-Path $base 'outside'
New-Item -ItemType Directory -Force -Path $work,$other,$binaries,$outside | Out-Null
[IO.File]::WriteAllText((Join-Path $root '.neuprose-latex-sandbox'), 'NeuProse LaTeX sandbox root v1')
[IO.File]::WriteAllText((Join-Path $work 'inside.txt'), 'inside')
[IO.File]::WriteAllText((Join-Path $other 'private.txt'), 'synthetic other build')
[IO.File]::WriteAllText((Join-Path $outside 'secret.txt'), 'synthetic fixture only')
[IO.File]::WriteAllText((Join-Path $toolchain 'readonly.txt'), 'unchanged')
$engine = Join-Path $binaries 'xelatex.exe'
& $compiler /nologo /optimize+ /platform:x64 /target:exe "/out:$engine" (Join-Path $PSScriptRoot 'Canary.cs')
if ($LASTEXITCODE -ne 0) { throw 'Failed to build the canary.' }
$converter = Join-Path $binaries 'xdvipdfmx.exe'
Copy-Item -LiteralPath $engine -Destination $converter
$digest = (Get-FileHash -Algorithm SHA256 -LiteralPath $engine).Hash
$converterDigest = (Get-FileHash -Algorithm SHA256 -LiteralPath $converter).Hash

$parts = @(('a' * 38), ('b' * 38), ('c' * 38), ('d' * 38), ('e' * 38))
$relative = [string]::Join('\', $parts)
$sourceDir = Join-Path $work $relative
$toolDir = Join-Path $toolchain $relative
New-Item -ItemType Directory -Force -Path $sourceDir,$toolDir | Out-Null
$entry = Join-Path $relative 'main.tex'
$sourceFile = Join-Path $work $entry
$toolFile = Join-Path $toolDir 'resource.dat'
if ($sourceFile.Length -le 260 -or $toolFile.Length -le 260) { throw 'Fixture does not exceed the legacy Windows path limit.' }
[IO.File]::WriteAllText($toolFile, 'synthetic resource')
$listener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0)
$listener.Start()
$env:NEUPROSE_CANARY_SECRET = 'not inherited'
try {
  [IO.File]::WriteAllLines($sourceFile, @((Join-Path $outside 'secret.txt'), (Join-Path $toolchain 'mutation.txt'), $listener.LocalEndpoint.Port, (Join-Path $other 'private.txt')))
  & $helper --sandbox-root $root --work-dir $work --toolchain-dir $toolchain --engine $engine --engine-sha256 $digest --converter-sha256 $converterDigest --entry $entry --timeout-ms 15000 --memory-mb 512
  $result = $LASTEXITCODE
} finally {
  $listener.Stop()
  Remove-Item Env:\NEUPROSE_CANARY_SECRET -ErrorAction SilentlyContinue
}
if ($result -ne 0) { throw "Long-path canary failed: $result" }
if ((Get-Content -Raw -LiteralPath (Join-Path $work 'neuprose-output.pdf')) -ne 'canary pdf') { throw 'Expected PDF output missing.' }
$seals = @(Get-ChildItem -LiteralPath (Join-Path $root '.neuprose-toolchain-seals') -File)
if ($seals.Count -ne 1 -or $seals[0].Extension -ne '.seal' -or $seals[0].FullName.Length -le 260) {
  throw 'Expected a single toolchain seal beyond the legacy Windows path limit.'
}
if (Get-ChildItem -LiteralPath $root -Filter '.neuprose-drive-*.lease' -Force) { throw 'A sandbox drive lease remains.' }
Write-Output "Long-path canary passed: source=$($sourceFile.Length), toolchain=$($toolFile.Length), seal=$($seals[0].FullName.Length) characters."
if (-not $KeepOutput) { Remove-Item -LiteralPath $base -Recurse -Force }
