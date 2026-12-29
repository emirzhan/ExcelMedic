$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$bmp = [Drawing.Bitmap]::new(256,256)
$g = [Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = 'AntiAlias'
$g.ScaleTransform(4,4)
$path = [Drawing.Drawing2D.GraphicsPath]::new()
$path.AddArc(0,0,34,34,180,90)
$path.AddArc(30,0,34,34,270,90)
$path.AddArc(30,30,34,34,0,90)
$path.AddArc(0,30,34,34,90,90)
$path.CloseFigure()
$g.FillPath([Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(10,144,126)),$path)
$p = [Drawing.Pen]::new([Drawing.Color]::FromArgb(149,239,203),4)
$p.LineJoin = 'Round'
function Draw-LogoLine([int[]]$coords) {
    $points = for ($i=0; $i -lt $coords.Length; $i+=2) { [Drawing.Point]::new($coords[$i],$coords[($i+1)]) }
    $g.DrawLines($p, [Drawing.Point[]]$points)
}
Draw-LogoLine @(15,23,15,13,49,13,49,23)
Draw-LogoLine @(15,42,15,51,49,51,49,42)
$p.Color = [Drawing.Color]::White
$p.Width = 5
$p.StartCap = $p.EndCap = 'Round'
Draw-LogoLine @(8,33,21,33,27,23,35,42,41,33,56,33)
$ms = [IO.MemoryStream]::new()
$bmp.Save($ms,[Drawing.Imaging.ImageFormat]::Png)
$writer = [IO.BinaryWriter]::new([IO.File]::Create((Join-Path $PSScriptRoot '../assets/ExcelMedic.ico')))
$writer.Write([byte[]]@(0,0,1,0,1,0,0,0,0,0,1,0,32,0))
$writer.Write([int]$ms.Length)
$writer.Write([int]22)
$writer.Write($ms.ToArray())
$writer.Dispose()
$g.Dispose()
$bmp.Dispose()
