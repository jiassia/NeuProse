param([string]$OutputDirectory = (Join-Path $PSScriptRoot 'out'))

$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $compiler -PathType Leaf)) {
  throw 'The 64-bit .NET Framework C# compiler is required.'
}
New-Item -ItemType Directory -Force -Path $OutputDirectory | Out-Null
$output = Join-Path $OutputDirectory 'NeuProseLatexSandbox.exe'
& $compiler /nologo /optimize+ /platform:x64 /target:exe "/out:$output" (Join-Path $PSScriptRoot 'Program.cs')
if ($LASTEXITCODE -ne 0) { throw "C# compiler exited with $LASTEXITCODE" }
Write-Output $output
