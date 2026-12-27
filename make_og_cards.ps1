Add-Type -AssemblyName System.Drawing

function Create-OgPreviewImage {
    param(
        [string]$outputPathPng,
        [string]$outputPathJpg
    )

    $width = 1200
    $height = 630

    $bmp = New-Object System.Drawing.Bitmap $width, $height, ([System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic

    # 1. Background Gradient (Deep Cosmos / Academic Navy)
    $p1 = New-Object System.Drawing.PointF 0.0, 0.0
    $p2 = New-Object System.Drawing.PointF ([float]$width), ([float]$height)
    $cTop = [System.Drawing.Color]::FromArgb(255, 12, 28, 52)
    $cBot = [System.Drawing.Color]::FromArgb(255, 4, 9, 18)
    $bgBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush $p1, $p2, $cTop, $cBot
    $g.FillRectangle($bgBrush, 0, 0, $width, $height)
    $bgBrush.Dispose()

    # 2. Subtle radial glows (Cyan on top-left, Amber on bottom-right)
    $glowPath = New-Object System.Drawing.Drawing2D.GraphicsPath
    $glowPath.AddEllipse(20, -50, 480, 480)
    $pbg = New-Object System.Drawing.Drawing2D.PathGradientBrush $glowPath
    $pbg.CenterColor = [System.Drawing.Color]::FromArgb(50, 6, 182, 212)
    $pbg.SurroundColors = @([System.Drawing.Color]::FromArgb(0, 4, 9, 18))
    $g.FillPath($pbg, $glowPath)
    $pbg.Dispose()
    $glowPath.Dispose()

    $glowPath2 = New-Object System.Drawing.Drawing2D.GraphicsPath
    $glowPath2.AddEllipse(750, 250, 520, 520)
    $pbg2 = New-Object System.Drawing.Drawing2D.PathGradientBrush $glowPath2
    $pbg2.CenterColor = [System.Drawing.Color]::FromArgb(45, 245, 158, 11)
    $pbg2.SurroundColors = @([System.Drawing.Color]::FromArgb(0, 4, 9, 18))
    $g.FillPath($pbg2, $glowPath2)
    $pbg2.Dispose()
    $glowPath2.Dispose()

    # 3. Outer Decorative Border Frame
    $borderPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(90, 245, 158, 11)), 2.5
    $g.DrawRectangle($borderPen, 24, 24, ($width - 48), ($height - 48))
    $borderPen.Dispose()

    $innerBorderPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(35, 255, 255, 255)), 1.0
    $g.DrawRectangle($innerBorderPen, 32, 32, ($width - 64), ($height - 64))
    $innerBorderPen.Dispose()

    # Corner Accents (Golden brackets)
    $cornerPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(230, 245, 158, 11)), 4.0
    $cLen = 42
    # Top-Left
    $g.DrawLine($cornerPen, 20, 20, (20 + $cLen), 20)
    $g.DrawLine($cornerPen, 20, 20, 20, (20 + $cLen))
    # Top-Right
    $g.DrawLine($cornerPen, ($width - 20), 20, ($width - 20 - $cLen), 20)
    $g.DrawLine($cornerPen, ($width - 20), 20, ($width - 20), (20 + $cLen))
    # Bottom-Left
    $g.DrawLine($cornerPen, 20, ($height - 20), (20 + $cLen), ($height - 20))
    $g.DrawLine($cornerPen, 20, ($height - 20), 20, ($height - 20 - $cLen))
    # Bottom-Right
    $g.DrawLine($cornerPen, ($width - 20), ($height - 20), ($width - 20 - $cLen), ($height - 20))
    $g.DrawLine($cornerPen, ($width - 20), ($height - 20), ($width - 20), ($height - 20 - $cLen))
    $cornerPen.Dispose()

    # 4. Left Side: Atom Crest Emblem
    $atomCx = 210.0
    $atomCy = 315.0
    $orbitRx = 145.0
    $orbitRy = 55.0

    # Shield container circle behind Atom
    $shieldBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(80, 15, 30, 55))
    $shieldPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(140, 245, 158, 11)), 2.0
    $g.FillEllipse($shieldBrush, [float]($atomCx - 165), [float]($atomCy - 165), 330.0, 330.0)
    $g.DrawEllipse($shieldPen, [float]($atomCx - 165), [float]($atomCy - 165), 330.0, 330.0)
    $shieldBrush.Dispose()
    $shieldPen.Dispose()

    # Orbit 1 (Horizontal Gold)
    $orbitGoldPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(240, 245, 158, 11)), 4.5
    $st1 = $g.Save()
    $g.TranslateTransform($atomCx, $atomCy)
    $g.RotateTransform(0)
    $g.DrawEllipse($orbitGoldPen, [float](-$orbitRx), [float](-$orbitRy), [float]($orbitRx * 2), [float]($orbitRy * 2))
    $g.Restore($st1)
    $orbitGoldPen.Dispose()

    # Orbit 2 (Rotated 60deg Cyan)
    $orbitCyanPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(235, 6, 182, 212)), 4.5
    $st2 = $g.Save()
    $g.TranslateTransform($atomCx, $atomCy)
    $g.RotateTransform(60)
    $g.DrawEllipse($orbitCyanPen, [float](-$orbitRx), [float](-$orbitRy), [float]($orbitRx * 2), [float]($orbitRy * 2))
    $elecCyanBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 6, 182, 212))
    $g.FillEllipse($elecCyanBrush, [float]($orbitRx * 0.9 - 10), -10.0, 20.0, 20.0)
    $elecCyanBrush.Dispose()
    $g.Restore($st2)
    $orbitCyanPen.Dispose()

    # Orbit 3 (Rotated 120deg Amber)
    $orbitAmberPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(240, 251, 191, 36)), 4.5
    $st3 = $g.Save()
    $g.TranslateTransform($atomCx, $atomCy)
    $g.RotateTransform(120)
    $g.DrawEllipse($orbitAmberPen, [float](-$orbitRx), [float](-$orbitRy), [float]($orbitRx * 2), [float]($orbitRy * 2))
    $elecAmberBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 251, 191, 36))
    $g.FillEllipse($elecAmberBrush, [float](-$orbitRx * 0.9 - 10), -10.0, 20.0, 20.0)
    $elecAmberBrush.Dispose()
    $g.Restore($st3)
    $orbitAmberPen.Dispose()

    # Orbit 1 Electron
    $elecGoldBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 245, 158, 11))
    $g.FillEllipse($elecGoldBrush, [float]($atomCx + $orbitRx * 0.9 - 11), [float]($atomCy - 11), 22.0, 22.0)
    $elecGoldBrush.Dispose()

    # Nucleus Glow & Core
    $nucGlowBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(80, 245, 158, 11))
    $g.FillEllipse($nucGlowBrush, [float]($atomCx - 46), [float]($atomCy - 46), 92.0, 92.0)
    $nucGlowBrush.Dispose()

    $np1 = New-Object System.Drawing.PointF(([float]($atomCx - 30)), ([float]($atomCy - 30)))
    $np2 = New-Object System.Drawing.PointF(([float]($atomCx + 30)), ([float]($atomCy + 30)))
    $nucCoreBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush($np1, $np2, [System.Drawing.Color]::FromArgb(255, 251, 191, 36), [System.Drawing.Color]::FromArgb(255, 217, 119, 6))
    $g.FillEllipse($nucCoreBrush, [float]($atomCx - 30), [float]($atomCy - 30), 60.0, 60.0)
    $nucCoreBrush.Dispose()

    $nucInnerBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $g.FillEllipse($nucInnerBrush, [float]($atomCx - 13), [float]($atomCy - 13), 26.0, 26.0)
    $nucInnerBrush.Dispose()

    # Under Atom: Badge
    $fontArial = New-Object System.Drawing.FontFamily "Arial"
    $fontTimes = New-Object System.Drawing.FontFamily "Georgia"

    $badgeFont = New-Object System.Drawing.Font $fontArial, 18, ([System.Drawing.FontStyle]::Bold)
    $badgeBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 245, 158, 11))
    $sfCenter = New-Object System.Drawing.StringFormat
    $sfCenter.Alignment = [System.Drawing.StringAlignment]::Center
    $g.DrawString("PHYSICS • CEG", $badgeFont, $badgeBrush, [float]$atomCx, [float]($atomCy + 125), $sfCenter)
    $badgeFont.Dispose()
    $badgeBrush.Dispose()

    # 5. Right Side Content
    $contentLeft = 415.0

    # Top Category Pill
    $pillBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(60, 245, 158, 11))
    $pillPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(180, 245, 158, 11)), 1.5
    $g.FillRectangle($pillBrush, [float]$contentLeft, 68.0, 480.0, 36.0)
    $g.DrawRectangle($pillPen, [float]$contentLeft, 68.0, 480.0, 36.0)
    $pillBrush.Dispose()
    $pillPen.Dispose()

    $pillFont = New-Object System.Drawing.Font $fontArial, 12, ([System.Drawing.FontStyle]::Bold)
    $pillTextBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 251, 191, 36))
    $sfPill = New-Object System.Drawing.StringFormat
    $sfPill.Alignment = [System.Drawing.StringAlignment]::Center
    $sfPill.LineAlignment = [System.Drawing.StringAlignment]::Center
    $pillRectF = [System.Drawing.RectangleF]::FromLTRB($contentLeft, 68.0, ($contentLeft + 480.0), 104.0)
    $g.DrawString("ANNA UNIVERSITY PHYSICS ASSOCIATION (AUPA)", $pillFont, $pillTextBrush, $pillRectF, $sfPill)
    $pillFont.Dispose()
    $pillTextBrush.Dispose()

    # Main Headline
    $titleFont = New-Object System.Drawing.Font $fontTimes, 45, ([System.Drawing.FontStyle]::Bold)
    $titleBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $g.DrawString("AUPA ALUMNI NETWORK", $titleFont, $titleBrush, [float]$contentLeft, 118.0)
    $titleFont.Dispose()
    $titleBrush.Dispose()

    # Subtitle
    $subFont = New-Object System.Drawing.Font $fontArial, 21, ([System.Drawing.FontStyle]::Bold)
    $subBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 245, 158, 11))
    $g.DrawString("Department of Physics • CEG Campus", $subFont, $subBrush, [float]$contentLeft, 192.0)
    $subFont.Dispose()
    $subBrush.Dispose()

    # Institution
    $instFont = New-Object System.Drawing.Font $fontArial, 16, ([System.Drawing.FontStyle]::Regular)
    $instBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(220, 203, 213, 225))
    $g.DrawString("College of Engineering Guindy • Anna University, Chennai", $instFont, $instBrush, [float]$contentLeft, 228.0)
    $instFont.Dispose()
    $instBrush.Dispose()

    # Divider Line
    $divPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(90, 245, 158, 11)), 2.0
    $g.DrawLine($divPen, [float]$contentLeft, 266.0, [float]($width - 65), 266.0)
    $divPen.Dispose()

    # Patron Badge Card
    $patronBg = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(50, 15, 39, 68))
    $patronPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(80, 6, 182, 212)), 1.5
    $g.FillRectangle($patronBg, [float]$contentLeft, 284.0, 715.0, 68.0)
    $g.DrawRectangle($patronPen, [float]$contentLeft, 284.0, 715.0, 68.0)
    $patronBg.Dispose()
    $patronPen.Dispose()

    $patronLabelFont = New-Object System.Drawing.Font $fontArial, 11, ([System.Drawing.FontStyle]::Bold)
    $patronLabelBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 6, 182, 212))
    $g.DrawString("HONORARY PATRONAGE & BLESSINGS", $patronLabelFont, $patronLabelBrush, [float]($contentLeft + 16), 294.0)
    $patronLabelFont.Dispose()
    $patronLabelBrush.Dispose()

    $patronNameFont = New-Object System.Drawing.Font $fontTimes, 20, ([System.Drawing.FontStyle]::Bold)
    $patronNameBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 255, 245, 210))
    $g.DrawString("Prof. Dr. R. Asokamani", $patronNameFont, $patronNameBrush, [float]($contentLeft + 16), 316.0)
    $patronNameFont.Dispose()
    $patronNameBrush.Dispose()

    # Features Badges Strip
    $featY = 372.0
    $features = @(
        "Global Alumni Directory",
        "Batch Chronicler & Heritage",
        "Conference & Mentorship"
    )
    $fx = $contentLeft
    foreach ($f in $features) {
        $fFont = New-Object System.Drawing.Font $fontArial, 12, ([System.Drawing.FontStyle]::Bold)
        $sz = $g.MeasureString($f, $fFont)
        $fRectW = [float]($sz.Width + 28)
        $fBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(60, 15, 39, 68))
        $fPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(120, 245, 158, 11)), 1.0
        $g.FillRectangle($fBrush, [float]$fx, [float]$featY, $fRectW, 34.0)
        $g.DrawRectangle($fPen, [float]$fx, [float]$featY, $fRectW, 34.0)
        $fBrush.Dispose()
        $fPen.Dispose()

        # Dot
        $dotB = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 245, 158, 11))
        $g.FillEllipse($dotB, [float]($fx + 10), [float]($featY + 13), 8.0, 8.0)
        $dotB.Dispose()

        $ftBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(240, 241, 245, 249))
        $g.DrawString($f, $fFont, $ftBrush, [float]($fx + 24), [float]($featY + 9))
        $ftBrush.Dispose()
        $fFont.Dispose()

        $fx += ($fRectW + 16.0)
    }

    # Footer Strip (URL & App Info)
    $footY = 445.0
    $urlFont = New-Object System.Drawing.Font $fontArial, 22, ([System.Drawing.FontStyle]::Bold)
    $urlBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 6, 182, 212))
    $g.DrawString("aupa-alumni.pages.dev", $urlFont, $urlBrush, [float]$contentLeft, [float]$footY)
    $urlFont.Dispose()
    $urlBrush.Dispose()

    $taglineFont = New-Object System.Drawing.Font $fontArial, 14, ([System.Drawing.FontStyle]::Regular)
    $taglineBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(180, 148, 163, 184))
    $g.DrawString("Official Progressive Web App (PWA) • Connect with Physics Alumni Worldwide", $taglineFont, $taglineBrush, [float]$contentLeft, [float]($footY + 36.0))
    $taglineFont.Dispose()
    $taglineBrush.Dispose()

    $fontArial.Dispose()
    $fontTimes.Dispose()
    $g.Dispose()

    # Save PNG
    $bmp.Save($outputPathPng, [System.Drawing.Imaging.ImageFormat]::Png)
    $pngLen = (Get-Item $outputPathPng).Length
    Write-Output "Successfully Saved PNG: $outputPathPng ($pngLen bytes / $([math]::Round($pngLen / 1024, 1)) KB)"

    # Save JPG with 92% quality
    $encoder = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.FormatDescription -eq 'JPEG' }
    $encoderParams = New-Object System.Drawing.Imaging.EncoderParameters 1
    $encoderParams.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter ([System.Drawing.Imaging.Encoder]::Quality), ([long]92)
    $bmp.Save($outputPathJpg, $encoder, $encoderParams)
    $jpgLen = (Get-Item $outputPathJpg).Length
    Write-Output "Successfully Saved JPG: $outputPathJpg ($jpgLen bytes / $([math]::Round($jpgLen / 1024, 1)) KB)"

    $bmp.Dispose()
}

# Square 600x600 Preview
function Create-OgSquareImage {
    param(
        [string]$outputPathPng,
        [string]$outputPathJpg
    )

    $size = 600
    $bmp = New-Object System.Drawing.Bitmap $size, $size, ([System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit

    # Background
    $p1 = New-Object System.Drawing.PointF 0.0, 0.0
    $p2 = New-Object System.Drawing.PointF ([float]$size), ([float]$size)
    $bgBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush $p1, $p2, ([System.Drawing.Color]::FromArgb(255, 12, 28, 52)), ([System.Drawing.Color]::FromArgb(255, 4, 9, 18))
    $g.FillRectangle($bgBrush, 0, 0, $size, $size)
    $bgBrush.Dispose()

    # Glow
    $glowPath = New-Object System.Drawing.Drawing2D.GraphicsPath
    $glowPath.AddEllipse(100, 80, 400, 400)
    $pbg = New-Object System.Drawing.Drawing2D.PathGradientBrush $glowPath
    $pbg.CenterColor = [System.Drawing.Color]::FromArgb(55, 245, 158, 11)
    $pbg.SurroundColors = @([System.Drawing.Color]::FromArgb(0, 4, 9, 18))
    $g.FillPath($pbg, $glowPath)
    $pbg.Dispose()
    $glowPath.Dispose()

    # Border
    $borderPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(110, 245, 158, 11)), 3.0
    $g.DrawRectangle($borderPen, 16, 16, ($size - 32), ($size - 32))
    $borderPen.Dispose()

    # Atom
    $cx = 300.0
    $cy = 210.0
    $rx = 155.0
    $ry = 58.0

    # Orbit 1 (Gold)
    $st1 = $g.Save()
    $g.TranslateTransform($cx, $cy)
    $goldPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(240, 245, 158, 11)), 5.0
    $g.DrawEllipse($goldPen, [float](-$rx), [float](-$ry), [float]($rx * 2), [float]($ry * 2))
    $g.Restore($st1)
    $goldPen.Dispose()

    # Orbit 2 (Cyan)
    $st2 = $g.Save()
    $g.TranslateTransform($cx, $cy)
    $g.RotateTransform(60)
    $cyanPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(235, 6, 182, 212)), 5.0
    $g.DrawEllipse($cyanPen, [float](-$rx), [float](-$ry), [float]($rx * 2), [float]($ry * 2))
    $elecCyan = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 6, 182, 212))
    $g.FillEllipse($elecCyan, [float]($rx * 0.9 - 11), -11.0, 22.0, 22.0)
    $elecCyan.Dispose()
    $g.Restore($st2)
    $cyanPen.Dispose()

    # Orbit 3 (Amber)
    $st3 = $g.Save()
    $g.TranslateTransform($cx, $cy)
    $g.RotateTransform(120)
    $amberPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(240, 251, 191, 36)), 5.0
    $g.DrawEllipse($amberPen, [float](-$rx), [float](-$ry), [float]($rx * 2), [float]($ry * 2))
    $elecAmb = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 251, 191, 36))
    $g.FillEllipse($elecAmb, [float](-$rx * 0.9 - 11), -11.0, 22.0, 22.0)
    $elecAmb.Dispose()
    $g.Restore($st3)
    $amberPen.Dispose()

    # Orbit 1 Electron
    $elecGold = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 245, 158, 11))
    $g.FillEllipse($elecGold, [float]($cx + $rx * 0.9 - 12), [float]($cy - 12), 24.0, 24.0)
    $elecGold.Dispose()

    # Nucleus
    $np1 = New-Object System.Drawing.PointF(([float]($cx - 36)), ([float]($cy - 36)))
    $np2 = New-Object System.Drawing.PointF(([float]($cx + 36)), ([float]($cy + 36)))
    $nucBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush($np1, $np2, [System.Drawing.Color]::FromArgb(255, 251, 191, 36), [System.Drawing.Color]::FromArgb(255, 217, 119, 6))
    $g.FillEllipse($nucBrush, [float]($cx - 36), [float]($cy - 36), 72.0, 72.0)
    $nucBrush.Dispose()

    $innerW = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $g.FillEllipse($innerW, [float]($cx - 16), [float]($cy - 16), 32.0, 32.0)
    $innerW.Dispose()

    # Typography
    $fontArial = New-Object System.Drawing.FontFamily "Arial"
    $fontTimes = New-Object System.Drawing.FontFamily "Georgia"
    $sf = New-Object System.Drawing.StringFormat
    $sf.Alignment = [System.Drawing.StringAlignment]::Center

    $aupaFont = New-Object System.Drawing.Font $fontTimes, 44, ([System.Drawing.FontStyle]::Bold)
    $aupaBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $g.DrawString("AUPA ALUMNI", $aupaFont, $aupaBrush, [float]$cx, 325.0, $sf)
    $aupaFont.Dispose()
    $aupaBrush.Dispose()

    $physFont = New-Object System.Drawing.Font $fontArial, 20, ([System.Drawing.FontStyle]::Bold)
    $physBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 245, 158, 11))
    $g.DrawString("DEPARTMENT OF PHYSICS", $physFont, $physBrush, [float]$cx, 390.0, $sf)
    $physFont.Dispose()
    $physBrush.Dispose()

    $cegFont = New-Object System.Drawing.Font $fontArial, 15, ([System.Drawing.FontStyle]::Regular)
    $cegBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(220, 203, 213, 225))
    $g.DrawString("CEG Campus • Anna University, Chennai", $cegFont, $cegBrush, [float]$cx, 428.0, $sf)
    $cegFont.Dispose()
    $cegBrush.Dispose()

    $patronF = New-Object System.Drawing.Font $fontArial, 14, ([System.Drawing.FontStyle]::Italic)
    $patronB = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 6, 182, 212))
    $g.DrawString("Patron: Prof. Dr. R. Asokamani", $patronF, $patronB, [float]$cx, 468.0, $sf)
    $patronF.Dispose()
    $patronB.Dispose()

    $urlF = New-Object System.Drawing.Font $fontArial, 16, ([System.Drawing.FontStyle]::Bold)
    $urlB = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 251, 191, 36))
    $g.DrawString("aupa-alumni.pages.dev", $urlF, $urlB, [float]$cx, 515.0, $sf)
    $urlF.Dispose()
    $urlB.Dispose()

    $fontArial.Dispose()
    $fontTimes.Dispose()
    $g.Dispose()

    # Save PNG
    $bmp.Save($outputPathPng, [System.Drawing.Imaging.ImageFormat]::Png)
    $pngLen = (Get-Item $outputPathPng).Length
    Write-Output "Successfully Saved Square PNG: $outputPathPng ($pngLen bytes / $([math]::Round($pngLen / 1024, 1)) KB)"

    # Save JPG
    $encoder = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.FormatDescription -eq 'JPEG' }
    $encoderParams = New-Object System.Drawing.Imaging.EncoderParameters 1
    $encoderParams.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter ([System.Drawing.Imaging.Encoder]::Quality), ([long]92)
    $bmp.Save($outputPathJpg, $encoder, $encoderParams)
    $jpgLen = (Get-Item $outputPathJpg).Length
    Write-Output "Successfully Saved Square JPG: $outputPathJpg ($jpgLen bytes / $([math]::Round($jpgLen / 1024, 1)) KB)"

    $bmp.Dispose()
}

Create-OgPreviewImage "og-preview.png" "og-preview.jpg"
Create-OgSquareImage "og-preview-square.png" "og-preview-square.jpg"
