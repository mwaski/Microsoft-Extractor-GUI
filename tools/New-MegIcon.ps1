# Original M.E.G. icon; deterministic geometry, no external image downloads.
param([Parameter(Mandatory)][string]$Path)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$sizes = @(16,24,32,48,64,128,256)
$frames = @()
foreach ($size in $sizes) {
    $bitmap = New-Object System.Drawing.Bitmap($size,$size,[System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $navy = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(20,44,70))
    $cyan = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(100,200,232))
    $white = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(226,239,255))
    $outer = [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(32,5),[System.Drawing.PointF]::new(56,15),[System.Drawing.PointF]::new(56,32),[System.Drawing.PointF]::new(52,44),[System.Drawing.PointF]::new(44,53),[System.Drawing.PointF]::new(32,60),[System.Drawing.PointF]::new(20,53),[System.Drawing.PointF]::new(12,44),[System.Drawing.PointF]::new(8,32),[System.Drawing.PointF]::new(8,15))
    $inner = [System.Drawing.PointF[]]@(
        [System.Drawing.PointF]::new(32,9),[System.Drawing.PointF]::new(52,17),[System.Drawing.PointF]::new(52,32),[System.Drawing.PointF]::new(48,42),[System.Drawing.PointF]::new(40,50),[System.Drawing.PointF]::new(32,56),[System.Drawing.PointF]::new(24,50),[System.Drawing.PointF]::new(16,42),[System.Drawing.PointF]::new(12,32),[System.Drawing.PointF]::new(12,17))
    $handle = [System.Drawing.PointF[]]@([System.Drawing.PointF]::new(44,46),[System.Drawing.PointF]::new(47,43),[System.Drawing.PointF]::new(55,51),[System.Drawing.PointF]::new(52,54))
    $memory = New-Object System.IO.MemoryStream
    try {
        $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $graphics.ScaleTransform([single]($size / 64),[single]($size / 64))
        $graphics.FillRectangle($navy,0,0,64,64)
        $graphics.FillPolygon($cyan,$outer)
        $graphics.FillPolygon($navy,$inner)
        $graphics.FillRectangle($white,19,20,10,10)
        $graphics.FillRectangle($white,34,20,10,10)
        $graphics.FillRectangle($white,19,35,10,10)
        $graphics.FillPolygon($cyan,$handle)
        $graphics.FillEllipse($cyan,30,32,18,18)
        $graphics.FillEllipse($navy,34,36,10,10)
        $bitmap.Save($memory,[System.Drawing.Imaging.ImageFormat]::Png)
        $frames += ,$memory.ToArray()
    } finally {
        $memory.Dispose(); $graphics.Dispose(); $bitmap.Dispose()
        $navy.Dispose(); $cyan.Dispose(); $white.Dispose()
    }
}
$stream = [IO.File]::Open($Path,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
$writer = New-Object System.IO.BinaryWriter($stream)
try {
    $writer.Write([uint16]0); $writer.Write([uint16]1); $writer.Write([uint16]$sizes.Count)
    $offset = 6 + 16 * $sizes.Count
    for ($i = 0; $i -lt $sizes.Count; $i++) {
        $dimension = if ($sizes[$i] -eq 256) { 0 } else { $sizes[$i] }
        $writer.Write([byte]$dimension); $writer.Write([byte]$dimension)
        $writer.Write([byte]0); $writer.Write([byte]0)
        $writer.Write([uint16]1); $writer.Write([uint16]32)
        $writer.Write([uint32]$frames[$i].Length); $writer.Write([uint32]$offset)
        $offset += $frames[$i].Length
    }
    foreach ($frame in $frames) { $writer.Write([byte[]]$frame) }
} finally { $writer.Dispose(); $stream.Dispose() }
