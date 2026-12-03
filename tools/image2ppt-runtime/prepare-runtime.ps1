param(
    [Parameter(Mandatory = $true)] [string] $BootstrapPython
)

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$pythonDir = Join-Path $root 'python'
$buildDir = Join-Path $root '.build'
$wheelDir = Join-Path $buildDir 'wheels'
$pythonZip = Join-Path $buildDir 'python-3.12.10-embed-amd64.zip'
$lock = Join-Path $root 'requirements.lock.txt'
$expectedHash = '4ACBED6DD1C744B0376E3B1CF57CE906F9DC9E95E68824584C8099A63025A3C3'

if (Test-Path -LiteralPath $pythonDir) {
    throw "The destination already exists: $pythonDir"
}
New-Item -ItemType Directory -Force -Path $wheelDir | Out-Null
Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.12.10/python-3.12.10-embed-amd64.zip' -OutFile $pythonZip
if ((Get-FileHash -Algorithm SHA256 -LiteralPath $pythonZip).Hash -ne $expectedHash) {
    throw 'Python embeddable distribution checksum mismatch.'
}
& $BootstrapPython -m pip download --index-url https://pypi.org/simple --require-hashes --only-binary=:all: --platform win_amd64 --python-version 312 --implementation cp --abi cp312 --dest $wheelDir -r $lock
if ($LASTEXITCODE -ne 0) { throw 'Could not download the locked Python wheels.' }
Expand-Archive -LiteralPath $pythonZip -DestinationPath $pythonDir
Set-Content -LiteralPath (Join-Path $pythonDir 'python312._pth') -Encoding Ascii -Value @('python312.zip', '.', 'Lib/site-packages', 'import site')
Copy-Item -LiteralPath (Join-Path $root 'sitecustomize.py') -Destination (Join-Path $pythonDir 'sitecustomize.py')
& $BootstrapPython -m pip install --no-index --find-links $wheelDir --require-hashes --only-binary=:all: --ignore-installed --platform win_amd64 --python-version 312 --implementation cp --abi cp312 --target (Join-Path $pythonDir 'Lib/site-packages') -r $lock
if ($LASTEXITCODE -ne 0) { throw 'Could not install the locked Python wheels.' }
& (Join-Path $pythonDir 'python.exe') -c 'import PIL, numpy, requests, yaml, pypdfium2, openai; print("Image2PPT Python dependencies are available")'
if ($LASTEXITCODE -ne 0) { throw 'Bundled Python dependency check failed.' }
