$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$aupaRoot  = Split-Path -Parent $scriptDir
$srcIcon   = Join-Path $aupaRoot 'icons\icon-512.png'
$srcOg     = Join-Path $aupaRoot 'og-preview.png'
$assetsDir = Join-Path $scriptDir 'Assets'
$listDir   = Join-Path $scriptDir 'StoreListing'

New-Item -ItemType Directory -Path $assetsDir -Force | Out-Null
New-Item -ItemType Directory -Path $listDir   -Force | Out-Null

$bgDark   = [System.Drawing.Color]::FromArgb(255, 15, 23, 42)     # #0f172a
$bgNavy   = [System.Drawing.Color]::FromArgb(255, 30, 58, 138)    # #1e3a8a
$accent   = [System.Drawing.Color]::FromArgb(255, 245, 158, 11)   # #f59e0b
$white    = [System.Drawing.Color]::White
$muted    = [System.Drawing.Color]::FromArgb(255, 203, 213, 225)

function New-IconPng([string]$outPath, [int]$w, [int]$h, [bool]$withPad, [System.Drawing.Color]$bg) {
    $bmp = New-Object System.Drawing.Bitmap($w, $h, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode      = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
    $g.InterpolationMode  = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.PixelOffsetMode    = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.CompositingQuality = [System.Drawing.Drawing2D.CompositingQuality]::HighQuality
    $g.Clear($bg)

    $img = [System.Drawing.Image]::FromFile($srcIcon)
    try {
        if ($withPad) {
            $side = [int]([Math]::Min($w, $h) * 0.68)
        } else {
            $side = [int]([Math]::Min($w, $h))
        }
        $x = [int](($w - $side) / 2)
        $y = [int](($h - $side) / 2)
        $g.DrawImage($img, $x, $y, $side, $side)
    } finally {
        $img.Dispose()
    }
    $g.Dispose()
    $bmp.Save($outPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
}

function New-BrandedCanvas([string]$outPath, [int]$w, [int]$h, [int]$logoSize, [bool]$vertical) {
    $bmp = New-Object System.Drawing.Bitmap($w, $h, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode      = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
    $g.InterpolationMode  = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.TextRenderingHint  = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit

    $rect = New-Object System.Drawing.Rectangle(0, 0, $w, $h)
    $grad = New-Object System.Drawing.Drawing2D.LinearGradientBrush($rect, $bgDark, $bgNavy, 135.0)
    $g.FillRectangle($grad, $rect)
    $grad.Dispose()

    # Subtle accent bar at top
    $barBrush = New-Object System.Drawing.SolidBrush($accent)
    $g.FillRectangle($barBrush, 0, 0, $w, [Math]::Max(4, [int]($h * 0.015)))
    $barBrush.Dispose()

    $img = [System.Drawing.Image]::FromFile($srcIcon)
    $titleBrush = New-Object System.Drawing.SolidBrush($white)
    $subBrush   = New-Object System.Drawing.SolidBrush($muted)
    $goldBrush  = New-Object System.Drawing.SolidBrush($accent)
    $sfCenter   = New-Object System.Drawing.StringFormat
    $sfCenter.Alignment = [System.Drawing.StringAlignment]::Center
    $sfCenter.LineAlignment = [System.Drawing.StringAlignment]::Center

    try {
        if ($vertical) {
            $lx = [int](($w - $logoSize) / 2)
            $ly = [int]($h * 0.24)
            $g.DrawImage($img, $lx, $ly, $logoSize, $logoSize)

            $fTitle = New-Object System.Drawing.Font('Segoe UI', [float]([Math]::Max(18, $w * 0.072)), [System.Drawing.FontStyle]::Bold)
            $fSub   = New-Object System.Drawing.Font('Segoe UI', [float]([Math]::Max(12, $w * 0.036)), [System.Drawing.FontStyle]::Regular)
            $fBadge = New-Object System.Drawing.Font('Segoe UI', [float]([Math]::Max(11, $w * 0.028)), [System.Drawing.FontStyle]::Bold)
            $g.DrawString('AUPA ALUMNI', $fTitle, $titleBrush, [System.Drawing.RectangleF]::new(30, $ly + $logoSize + 28, $w - 60, 100), $sfCenter)
            $g.DrawString("Department of Physics`nCEG, Anna University", $fSub, $subBrush, [System.Drawing.RectangleF]::new(30, $ly + $logoSize + 120, $w - 60, 120), $sfCenter)
            $g.DrawString('PATRON: PROF. DR. R. ASOKAMANI', $fBadge, $goldBrush, [System.Drawing.RectangleF]::new(30, $h - 140, $w - 60, 60), $sfCenter)
            $fTitle.Dispose(); $fSub.Dispose(); $fBadge.Dispose()
        } else {
            $lx = [int]($w * 0.11)
            $ly = [int](($h - $logoSize) / 2)
            $g.DrawImage($img, $lx, $ly, $logoSize, $logoSize)

            $tx = $lx + $logoSize + [int]($w * 0.05)
            $tw = $w - $tx - [int]($w * 0.06)
            $sfLeft = New-Object System.Drawing.StringFormat
            $sfLeft.Alignment = [System.Drawing.StringAlignment]::Near
            $sfLeft.LineAlignment = [System.Drawing.StringAlignment]::Center

            $fTitle = New-Object System.Drawing.Font('Segoe UI', [float]([Math]::Max(16, $h * 0.13)), [System.Drawing.FontStyle]::Bold)
            $fSub   = New-Object System.Drawing.Font('Segoe UI', [float]([Math]::Max(10, $h * 0.062)), [System.Drawing.FontStyle]::Regular)
            $g.DrawString('AUPA Alumni Network', $fTitle, $titleBrush, [System.Drawing.RectangleF]::new($tx, $h * 0.25, $tw, $h * 0.28), $sfLeft)
            $g.DrawString("Dept. of Physics, CEG • Anna University", $fSub, $subBrush, [System.Drawing.RectangleF]::new($tx, $h * 0.52, $tw, $h * 0.20), $sfLeft)
            $fTitle.Dispose(); $fSub.Dispose(); $sfLeft.Dispose()
        }
    } finally {
        $img.Dispose(); $titleBrush.Dispose(); $subBrush.Dispose(); $goldBrush.Dispose(); $sfCenter.Dispose()
    }

    $g.Dispose()
    $bmp.Save($outPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
}

function New-MultiSizeIco([string]$outPath) {
    $sizes = @(16, 32, 48, 64, 128, 256)
    $pngBlobs = @()
    $src = [System.Drawing.Image]::FromFile($srcIcon)
    try {
        foreach ($s in $sizes) {
            $bmp = New-Object System.Drawing.Bitmap($s, $s, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
            $g = [System.Drawing.Graphics]::FromImage($bmp)
            $g.InterpolationMode  = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
            $g.SmoothingMode      = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
            $g.Clear([System.Drawing.Color]::Transparent)
            $g.DrawImage($src, 0, 0, $s, $s)
            $g.Dispose()
            $ms = New-Object System.IO.MemoryStream
            $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
            $pngBlobs += ,($ms.ToArray())
            $ms.Dispose()
            $bmp.Dispose()
        }
    } finally {
        $src.Dispose()
    }

    $fs = [System.IO.File]::Create($outPath)
    $bw = New-Object System.IO.BinaryWriter($fs)
    try {
        $bw.Write([uint16]0)                 # Reserved
        $bw.Write([uint16]1)                 # Type: ICO
        $bw.Write([uint16]$sizes.Count)      # Image count
        $offset = 6 + (16 * $sizes.Count)
        for ($i = 0; $i -lt $sizes.Count; $i++) {
            $s = $sizes[$i]
            $blob = $pngBlobs[$i]
            $bw.Write([byte]($(if ($s -ge 256) { 0 } else { $s })))
            $bw.Write([byte]($(if ($s -ge 256) { 0 } else { $s })))
            $bw.Write([byte]0)
            $bw.Write([byte]0)
            $bw.Write([uint16]1)
            $bw.Write([uint16]32)
            $bw.Write([uint32]$blob.Length)
            $bw.Write([uint32]$offset)
            $offset += $blob.Length
        }
        foreach ($blob in $pngBlobs) {
            $bw.Write($blob)
        }
    } finally {
        $bw.Dispose(); $fs.Dispose()
    }
}

# MSIX Core Assets
$trans = [System.Drawing.Color]::Transparent
New-IconPng (Join-Path $assetsDir 'StoreLogo.png') 50 50 $false $trans
New-IconPng (Join-Path $assetsDir 'Square44x44Logo.png') 44 44 $false $trans
foreach ($ts in @(16, 24, 32, 48, 256)) {
    New-IconPng (Join-Path $assetsDir "Square44x44Logo.targetsize-$ts.png") $ts $ts $false $trans
    New-IconPng (Join-Path $assetsDir "Square44x44Logo.altform-unplated_targetsize-$ts.png") $ts $ts $false $trans
}
New-IconPng (Join-Path $assetsDir 'Square150x150Logo.png') 150 150 $true $bgDark
New-IconPng (Join-Path $assetsDir 'Square310x310Logo.png') 310 310 $true $bgDark
New-BrandedCanvas (Join-Path $assetsDir 'Wide310x150Logo.png') 310 150 96 $false
New-BrandedCanvas (Join-Path $assetsDir 'SplashScreen.png') 620 300 150 $false
New-MultiSizeIco (Join-Path $scriptDir 'app.ico')

# Store Listing Assets
New-IconPng (Join-Path $listDir 'StoreIcon_300x300.png') 300 300 $false $trans
New-BrandedCanvas (Join-Path $listDir 'BoxArt_1080x1080.png') 1080 1080 420 $true
New-BrandedCanvas (Join-Path $listDir 'PosterArt_720x1080.png') 720 1080 340 $true
New-BrandedCanvas (Join-Path $listDir 'SuperHero_1920x1080.png') 1920 1080 360 $false

# Also create a 1366x768 desktop banner/preview backup from og-preview.png
if (Test-Path $srcOg) {
    $bmp = New-Object System.Drawing.Bitmap(1366, 768, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.Clear($bgDark)
    $og = [System.Drawing.Image]::FromFile($srcOg)
    try {
        $scale = [Math]::Min(1366.0 / $og.Width, 768.0 / $og.Height)
        $dw = [int]($og.Width * $scale)
        $dh = [int]($og.Height * $scale)
        $g.DrawImage($og, [int]((1366 - $dw) / 2), [int]((768 - $dh) / 2), $dw, $dh)
    } finally {
        $og.Dispose()
    }
    $g.Dispose()
    $bmp.Save((Join-Path $listDir 'Preview_1366x768.png'), [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
}

Write-Host "Generated all MSIX & Store listing assets successfully!"
Get-ChildItem $assetsDir | Select-Object Name, Length
Get-ChildItem $listDir   | Select-Object Name, Length
