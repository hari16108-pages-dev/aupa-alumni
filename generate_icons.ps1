Add-Type -AssemblyName System.Drawing

$iconsDir = "c:\SRIMATHI RADHARANI\SRI RADHA KRSNA\SATHYABAMA\android OS\apps creation\AUPA\icons"

function Draw-AupaIcon([int]$size, [string]$filePath, [bool]$maskable = $false) {
    $bmp = New-Object System.Drawing.Bitmap($size, $size)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic

    # Background
    $bgBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
        (New-Object System.Drawing.PointF(0, 0)),
        (New-Object System.Drawing.PointF($size, $size)),
        [System.Drawing.Color]::FromArgb(255, 15, 39, 68),   # #0f2744
        [System.Drawing.Color]::FromArgb(255, 6, 13, 23)     # #060d17
    )

    if ($maskable) {
        $g.FillRectangle($bgBrush, 0, 0, $size, $size)
    } else {
        $cornerRad = [int]($size * 0.22)
        $rect = New-Object System.Drawing.Rectangle(0, 0, $size, $size)
        $path = New-Object System.Drawing.Drawing2D.GraphicsPath
        $d = $cornerRad * 2
        $path.AddArc($rect.X, $rect.Y, $d, $d, 180, 90)
        $path.AddArc($rect.Right - $d, $rect.Y, $d, $d, 270, 90)
        $path.AddArc($rect.Right - $d, $rect.Bottom - $d, $d, $d, 0, 90)
        $path.AddArc($rect.X, $rect.Bottom - $d, $d, $d, 90, 90)
        $path.CloseFigure()
        $g.FillPath($bgBrush, $path)

        # Border
        $borderPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(120, 245, 158, 11), [Math]::Max(1.0, $size * 0.015))
        $g.DrawPath($borderPen, $path)
    }

    $cx = $size / 2.0
    $cy = $size * 0.44

    # Outer Orbital Ring 1
    $goldPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(220, 245, 158, 11), [Math]::Max(2.0, $size * 0.025))
    $orbitRadiusX = $size * 0.32
    $orbitRadiusY = $size * 0.12

    # Draw 3 atomic orbital ellipses rotated around center
    $state = $g.Save()
    $g.TranslateTransform($cx, $cy)
    $g.RotateTransform(0)
    $g.DrawEllipse($goldPen, -$orbitRadiusX, -$orbitRadiusY, ($orbitRadiusX * 2), ($orbitRadiusY * 2))
    $g.Restore($state)

    $state2 = $g.Save()
    $g.TranslateTransform($cx, $cy)
    $g.RotateTransform(60)
    $cyanPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(210, 6, 182, 212), [Math]::Max(2.0, $size * 0.025))
    $g.DrawEllipse($cyanPen, -$orbitRadiusX, -$orbitRadiusY, ($orbitRadiusX * 2), ($orbitRadiusY * 2))
    $g.Restore($state2)

    $state3 = $g.Save()
    $g.TranslateTransform($cx, $cy)
    $g.RotateTransform(120)
    $amberPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(220, 251, 191, 36), [Math]::Max(2.0, $size * 0.025))
    $g.DrawEllipse($amberPen, -$orbitRadiusX, -$orbitRadiusY, ($orbitRadiusX * 2), ($orbitRadiusY * 2))
    $g.Restore($state3)

    # Nucleus core
    $coreRad = [Math]::Max(4.0, $size * 0.08)
    $coreBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 251, 191, 36))
    $g.FillEllipse($coreBrush, ($cx - $coreRad), ($cy - $coreRad), ($coreRad * 2), ($coreRad * 2))

    $innerCoreRad = $coreRad * 0.45
    $innerCoreBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $g.FillEllipse($innerCoreBrush, ($cx - $innerCoreRad), ($cy - $innerCoreRad), ($innerCoreRad * 2), ($innerCoreRad * 2))

    # Electron dots on orbits
    $dotRad = [Math]::Max(2.5, $size * 0.03)
    $dotBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 245, 158, 11))
    $g.FillEllipse($dotBrush, ($cx + $orbitRadiusX * 0.9 - $dotRad), ($cy - $dotRad), ($dotRad * 2), ($dotRad * 2))

    # Text "AUPA"
    $fontSize = [Math]::Max(8.0, $size * 0.15)
    $fontFamily = New-Object System.Drawing.FontFamily("Arial")
    $font = New-Object System.Drawing.Font($fontFamily, $fontSize, [System.Drawing.FontStyle]::Bold)
    $textBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(255, 241, 245, 249))
    $sf = New-Object System.Drawing.StringFormat
    $sf.Alignment = [System.Drawing.StringAlignment]::Center
    $sf.LineAlignment = [System.Drawing.StringAlignment]::Center

    $textY = $size * 0.76
    $g.DrawString("AUPA", $font, $textBrush, $cx, $textY, $sf)

    # Subtext "PHYSICS • CEG" for larger icons
    if ($size -ge 128) {
        $subFontSize = [Math]::Max(6.0, $size * 0.052)
        $subFont = New-Object System.Drawing.Font($fontFamily, $subFontSize, [System.Drawing.FontStyle]::Bold)
        $subBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(230, 245, 158, 11))
        $subY = $size * 0.88
        $g.DrawString("PHYSICS • CEG", $subFont, $subBrush, $cx, $subY, $sf)
    }

    $g.Dispose()
    $bmp.Save($filePath, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
    Write-Output "Generated: $filePath ($size x $size)"
}

$sizes = @(72, 96, 128, 144, 152, 180, 192, 384, 512)
foreach ($s in $sizes) {
    Draw-AupaIcon $s "$iconsDir\icon-$s.png" $false
}
# Maskable versions
Draw-AupaIcon 192 "$iconsDir\icon-maskable-192.png" $true
Draw-AupaIcon 512 "$iconsDir\icon-maskable-512.png" $true
# Apple Touch Icon
Copy-Item "$iconsDir\icon-180.png" "$iconsDir\apple-touch-icon.png" -Force
