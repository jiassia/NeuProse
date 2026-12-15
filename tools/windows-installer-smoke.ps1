# Use a fresh, disposable Windows runner. This script never runs the installer on a developer account.
$ErrorActionPreference = 'Stop'
if ($env:GITHUB_ACTIONS -ne 'true' -or $env:RUNNER_ENVIRONMENT -ne 'github-hosted' -or $env:RUNNER_OS -ne 'Windows') {
  throw 'Only run this install/uninstall check on a disposable GitHub-hosted Windows VM.'
}
$repo = (Resolve-Path -LiteralPath $env:GITHUB_WORKSPACE).Path
$qa = Join-Path $repo '思路/NeuProse-v2/Phase-4/windows-installed-smoke'
$evidence = Join-Path $env:RUNNER_TEMP 'neuprose-install-evidence'
$dist = Join-Path $env:RUNNER_TEMP 'neuprose-installer'
$testResults = Join-Path $env:RUNNER_TEMP 'neuprose-windows-test-results'
function Get-NeuproseUninstallRegistration {
  foreach ($hive in @('HKCU', 'HKLM')) {
    $key = "${hive}:/Software/Microsoft/Windows/CurrentVersion/Uninstall"
    if (!(Test-Path -LiteralPath $key)) { continue }
    foreach ($entry in (Get-ChildItem -LiteralPath $key)) {
      $name = $entry.GetValue('DisplayName')
      if ($name -like 'Neuprose*') {
        [pscustomobject]@{
          hive = $hive
          name = $name
          version = $entry.GetValue('DisplayVersion')
          command = $entry.GetValue('UninstallString')
        }
      }
    }
  }
}
if ((Get-NeuproseUninstallRegistration) -or (Test-Path -LiteralPath $qa)) { throw 'The runner has an existing installation or test directory.' }
$version = (Get-Content -Raw -LiteralPath (Join-Path $repo 'apps/shell/package.json') | ConvertFrom-Json).version
$installer = (Get-Item -LiteralPath (Join-Path $dist "Neuprose-Setup-$version.exe")).FullName
$null = New-Item -ItemType Directory -Path (Split-Path $qa -Parent) -Force
$null = New-Item -ItemType Directory -Path $evidence
$exe = Join-Path $qa 'Neuprose.exe'
$uninstaller = Join-Path $qa 'Uninstall Neuprose.exe'
$receipt = [ordered]@{
  revision = $env:GITHUB_SHA
  version = $version
  installerSHA256 = (Get-FileHash -LiteralPath $installer).Hash
  installExitCode = $null
  installed = $false
  registration = $null
  payloadVerified = $false
  desktopVerified = $false
  uninstallExitCode = $null
  executableRemoved = $false
  registrationRemoved = $false
  uninstalled = $false
}
try {
  # NSIS requires the destination switch last, without quotes around the path.
  $install = Start-Process -FilePath $installer -ArgumentList "/S /currentuser /D=$qa" -Wait -PassThru -WindowStyle Hidden
  $receipt.installExitCode = $install.ExitCode
  $registration = @(Get-NeuproseUninstallRegistration)
  $receipt.registration = $registration
  if ($install.ExitCode -ne 0 -or !(Test-Path -LiteralPath $exe -PathType Leaf) -or !(Test-Path -LiteralPath $uninstaller -PathType Leaf)) { throw 'Silent installation did not complete.' }
  $expectedCommand = '"{0}" /currentuser' -f $uninstaller
  if ($registration.Count -ne 1 -or $registration[0].hive -ne 'HKCU' -or $registration[0].version -ne $version -or $registration[0].command -ne $expectedCommand) {
    throw 'The installer did not register the expected per-user version and uninstall command.'
  }
  $receipt.installed = $true
  $env:PRODUCT_VERSION = $version
  node tools/check-native-package.cjs $qa (Join-Path $qa 'resources') 'win-nsis' > (Join-Path $evidence 'installed-package.json')
  if ($LASTEXITCODE) { throw 'Installed package failed inspection.' }
  $receipt.payloadVerified = $true
  $env:PYTHONUTF8 = '1'
  python tools/verify-research-demo.py (Join-Path $qa 'resources/demo-research-workspace') > (Join-Path $evidence 'installed-demo.json')
  if ($LASTEXITCODE) { throw 'Installed demo failed inspection.' }
  $env:NEUPROSE_E2E_EXECUTABLE = $exe
  $env:NEUPROSE_E2E_EXPECT_APP_ARCH = 'x64'
  $env:NEUPROSE_E2E_EXPECT_APP_VERSION = $version
  $env:NEUPROSE_RESEARCH_DEMO_QA_OUTPUT = $evidence
  # Playwright uses its output directory for isolated HOME/user-data; never attach it.
  npx.cmd --no-install playwright test --config e2e/playwright.config.ts phase-3-offline-demo.spec.ts --reporter=line --output $testResults
  if ($LASTEXITCODE) { throw 'Installed desktop interaction failed.' }
  if (!(Test-Path -LiteralPath (Join-Path $evidence 'desktop-demo-acceptance.json') -PathType Leaf)) { throw 'Desktop acceptance receipt missing.' }
  $receipt.desktopVerified = $true
} finally {
  try {
    if (Test-Path -LiteralPath $uninstaller -PathType Leaf) {
      $uninstall = Start-Process -FilePath $uninstaller -ArgumentList '/S /currentuser' -Wait -PassThru -WindowStyle Hidden
      $receipt.uninstallExitCode = $uninstall.ExitCode
      for ($i = 0; $i -lt 60; $i++) {
        if (!(Test-Path -LiteralPath $exe) -and !(Get-NeuproseUninstallRegistration)) { break }
        Start-Sleep -Seconds 1
      }
    }
  } finally {
    $receipt.executableRemoved = !(Test-Path -LiteralPath $exe)
    $receipt.registrationRemoved = !(Get-NeuproseUninstallRegistration)
    $receipt.uninstalled = $receipt.uninstallExitCode -eq 0 -and $receipt.executableRemoved -and $receipt.registrationRemoved
    $receipt | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $evidence 'installer-receipt.json') -Encoding utf8
  }
}
if (!$receipt.uninstalled) { throw 'Uninstaller did not remove the executable and its registration.' }
