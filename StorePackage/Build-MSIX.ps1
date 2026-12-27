param(
    [string]$IdentityName         = 'Veerabagu.AUPAAlumni',
    [string]$Publisher            = 'CN=C896552F-2D8E-44CB-A610-AF2B75CE7B5C',
    [string]$PublisherDisplayName = 'Veerabagu',
    [string]$DisplayName          = 'AUPA CEG Alumni',
    [string]$Version              = '1.0.0.0'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$pkgAssets = Join-Path $scriptDir 'Assets'
$stageDir  = Join-Path $scriptDir 'stage'
$distDir   = Join-Path $scriptDir 'dist'
$libNet462 = Join-Path $scriptDir 'libs\webview2\lib\net462'
$loaderX64 = Join-Path $scriptDir 'libs\webview2\runtimes\win-x64\native\WebView2Loader.dll'
$exeName   = 'AupaAlumni.exe'

$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'

function Find-WinGetTool([string]$name) {
    $cmd = Get-Command $name -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    $found = Get-ChildItem "$env:LOCALAPPDATA\Microsoft\WinGet\Packages" -Filter "$name" -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -notmatch 'x86|arm' } |
        Select-Object -First 1 -ExpandProperty FullName
    if ($found) { return $found }
    $sdk = Get-ChildItem 'C:\Program Files (x86)\Windows Kits\10\bin' -Filter "$name" -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -match 'x64' } |
        Sort-Object FullName -Descending |
        Select-Object -First 1 -ExpandProperty FullName
    return $sdk
}

$makeAppx = Find-WinGetTool 'makeappx.exe'
$makePri  = Find-WinGetTool 'makepri.exe'

foreach ($pair in @(@('csc.exe', $csc), @('makeappx.exe', $makeAppx), @('makepri.exe', $makePri), @('WebView2Loader.dll', $loaderX64))) {
    if (-not $pair[1] -or -not (Test-Path $pair[1])) {
        throw "Required build tool/file not found: $($pair[0]) ($($pair[1]))"
    }
}

Write-Host "Using makeappx: $makeAppx"
Write-Host "Using makepri:  $makePri"

if (Test-Path $stageDir) { Remove-Item $stageDir -Recurse -Force }
New-Item -ItemType Directory -Path $stageDir -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $stageDir 'Assets') -Force | Out-Null
New-Item -ItemType Directory -Path $distDir -Force | Out-Null

# 1. Compile native C# WinForms + WebView2 desktop app
$csFile  = Join-Path $scriptDir 'AupaAlumniApp.cs'
$icoFile = Join-Path $scriptDir 'app.ico'
$exeOut  = Join-Path $stageDir $exeName
$wvCore  = Join-Path $libNet462 'Microsoft.Web.WebView2.Core.dll'
$wvWinF  = Join-Path $libNet462 'Microsoft.Web.WebView2.WinForms.dll'

Write-Host "Compiling $exeName..."
& $csc /nologo /target:winexe /optimize+ /platform:x64 `
    /win32icon:"$icoFile" `
    /out:"$exeOut" `
    /reference:System.dll `
    /reference:System.Drawing.dll `
    /reference:System.Windows.Forms.dll `
    /reference:"$wvCore" `
    /reference:"$wvWinF" `
    "$csFile"
if ($LASTEXITCODE -ne 0) { throw "csc.exe failed with exit code $LASTEXITCODE" }

# 2. Copy runtime DLLs & app assets
Copy-Item $wvCore    (Join-Path $stageDir 'Microsoft.Web.WebView2.Core.dll') -Force
Copy-Item $wvWinF    (Join-Path $stageDir 'Microsoft.Web.WebView2.WinForms.dll') -Force
Copy-Item $loaderX64 (Join-Path $stageDir 'WebView2Loader.dll') -Force
Copy-Item (Join-Path $pkgAssets '*') (Join-Path $stageDir 'Assets') -Recurse -Force

# 3. Write AppxManifest.xml
function Escape-Xml([string]$s) {
    return [System.Security.SecurityElement]::Escape($s)
}

$manifestXml = @"
<?xml version="1.0" encoding="utf-8"?>
<Package
  xmlns="http://schemas.microsoft.com/appx/manifest/foundation/windows10"
  xmlns:uap="http://schemas.microsoft.com/appx/manifest/uap/windows10"
  xmlns:rescap="http://schemas.microsoft.com/appx/manifest/foundation/windows10/restrictedcapabilities"
  IgnorableNamespaces="uap rescap">

  <Identity
    Name="$(Escape-Xml $IdentityName)"
    Publisher="$(Escape-Xml $Publisher)"
    Version="$(Escape-Xml $Version)"
    ProcessorArchitecture="x64" />

  <Properties>
    <DisplayName>$(Escape-Xml $DisplayName)</DisplayName>
    <PublisherDisplayName>$(Escape-Xml $PublisherDisplayName)</PublisherDisplayName>
    <Logo>Assets\StoreLogo.png</Logo>
    <Description>Official Alumni Portal of Anna University Physics Association (AUPA), Department of Physics, College of Engineering Guindy (CEG), Anna University, Chennai. Patron: Prof. Dr. R. Asokamani.</Description>
  </Properties>

  <Dependencies>
    <TargetDeviceFamily Name="Windows.Desktop" MinVersion="10.0.17763.0" MaxVersionTested="10.0.26100.0" />
  </Dependencies>

  <Resources>
    <Resource Language="en-us" />
  </Resources>

  <Applications>
    <Application
      Id="App"
      Executable="$exeName"
      EntryPoint="Windows.FullTrustApplication">
      <uap:VisualElements
        DisplayName="$(Escape-Xml $DisplayName)"
        Description="Connect with CEG Physics Alumni (1975–2026+), explore jobs, memories, research hubs, and community updates."
        BackgroundColor="#0f172a"
        Square150x150Logo="Assets\Square150x150Logo.png"
        Square44x44Logo="Assets\Square44x44Logo.png">
        <uap:DefaultTile
          Wide310x150Logo="Assets\Wide310x150Logo.png"
          Square310x310Logo="Assets\Square310x310Logo.png">
          <uap:ShowNameOnTiles>
            <uap:ShowOn Tile="square150x150Logo" />
            <uap:ShowOn Tile="wide310x150Logo" />
          </uap:ShowNameOnTiles>
        </uap:DefaultTile>
        <uap:SplashScreen Image="Assets\SplashScreen.png" BackgroundColor="#0f172a" />
      </uap:VisualElements>
    </Application>
  </Applications>

  <Capabilities>
    <Capability Name="internetClient" />
    <rescap:Capability Name="runFullTrust" />
  </Capabilities>
</Package>
"@

$manifestPath = Join-Path $stageDir 'AppxManifest.xml'
[System.IO.File]::WriteAllText($manifestPath, $manifestXml, [System.Text.UTF8Encoding]::new($false))
Copy-Item $manifestPath (Join-Path $scriptDir 'AppxManifest.xml') -Force

# 4. Generate resources.pri
$priConfig = Join-Path $stageDir 'priconfig.xml'
& $makePri createconfig /cf "$priConfig" /dq en-US /o | Out-Host
if ($LASTEXITCODE -ne 0) { throw "makepri createconfig failed" }

& $makePri new /pr "$stageDir" /cf "$priConfig" /mn "$manifestPath" /of (Join-Path $stageDir 'resources.pri') /o | Out-Host
if ($LASTEXITCODE -ne 0) { throw "makepri new failed" }
Remove-Item $priConfig -Force

# 5. Pack MSIX
$msixPath = Join-Path $distDir "AUPAAlumni_$($Version)_x64.msix"
if (Test-Path $msixPath) { Remove-Item $msixPath -Force }
& $makeAppx pack /d "$stageDir" /p "$msixPath" /o | Out-Host
if ($LASTEXITCODE -ne 0) { throw "makeappx pack failed with exit code $LASTEXITCODE" }

$sizeMB = [Math]::Round((Get-Item $msixPath).Length / 1MB, 2)
Write-Host "Built MSIX successfully: $msixPath ($sizeMB MB)"
