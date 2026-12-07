# ==============================================================================
# PDF 余白自動トリミング → PNG 画像変換スクリプト (PowerShell 5.1 / 外部ツール不要)
# ==============================================================================
param(
    [string]$PdfPath = "",        # ◆対象PDFパス 　（●省略時はファイル選択ダイアログを表示）
    [string]$OutputDir = "",      # ◆出力先フォルダ（●省略時はPDFと同じフォルダ） ※上書き保存、ファイル名に_croppedを付加
    [int]$Dpi = 200,              # 変換解像度（目安: 150=標準, 200=資料・Web掲載向け, 300=高精細）
    [int]$MarginPx = 15,          # ◆切り抜き後に周囲へ残す余白(px)
    [int]$WhiteThreshold = 250    # 余白(白)とみなすRGBしきい値 (0〜255)
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# 1. 必要な .NET / WinRT アセンブリを読み込む
Add-Type -AssemblyName System.Runtime.WindowsRuntime
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms

$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]

# 2. 高速トリミング用 C# ヘルパー (LockBits によるメモリ一括走査)
if (-not ("PdfImageCropper" -as [type])) {
    Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

public static class PdfImageCropper
{
    public static Bitmap CropWhiteMargin(Bitmap source, int whiteThreshold, int marginPx)
    {
        int w = source.Width;
        int h = source.Height;
        Rectangle fullRect = new Rectangle(0, 0, w, h);
        BitmapData data = source.LockBits(fullRect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        int minX = w, minY = h, maxX = -1, maxY = -1;

        try
        {
            int stride = Math.Abs(data.Stride);
            byte[] pixels = new byte[stride * h];
            Marshal.Copy(data.Scan0, pixels, 0, pixels.Length);

            for (int y = 0; y < h; y++)
            {
                int rowOffset = y * stride;
                for (int x = 0; x < w; x++)
                {
                    int idx = rowOffset + (x * 4);
                    byte b = pixels[idx];
                    byte g = pixels[idx + 1];
                    byte r = pixels[idx + 2];
                    byte a = pixels[idx + 3];

                    // 透明でなく、かつ白しきい値未満のピクセルをコンテンツ領域として検出
                    if (a > 10 && (r < whiteThreshold || g < whiteThreshold || b < whiteThreshold))
                    {
                        if (x < minX) minX = x;
                        if (x > maxX) maxX = x;
                        if (y < minY) minY = y;
                        if (y > maxY) maxY = y;
                    }
                }
            }
        }
        finally
        {
            source.UnlockBits(data);
        }

        // 全白ページの場合は元画像をそのまま複製して返す
        if (maxX < minX || maxY < minY)
        {
            return new Bitmap(source);
        }

        int cropX = Math.Max(0, minX - marginPx);
        int cropY = Math.Max(0, minY - marginPx);
        int cropRight = Math.Min(w - 1, maxX + marginPx);
        int cropBottom = Math.Min(h - 1, maxY + marginPx);
        int cropW = cropRight - cropX + 1;
        int cropH = cropBottom - cropY + 1;

        Bitmap result = new Bitmap(cropW, cropH, PixelFormat.Format32bppArgb);
        using (Graphics gr = Graphics.FromImage(result))
        {
            gr.Clear(Color.White);
            gr.DrawImage(
                source,
                new Rectangle(0, 0, cropW, cropH),
                new Rectangle(cropX, cropY, cropW, cropH),
                GraphicsUnit.Pixel
            );
        }
        return result;
    }
}
"@
}

# 3. WinRT 非同期メソッド待機ヘルパー
$asTaskGenericMethod = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq "AsTask" -and
    $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]

$asTaskActionMethod = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq "AsTask" -and
    $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq "IAsyncAction"
})[0]

function Invoke-AwaitWinRtOp {
    param($WinRtTask, [Type]$ResultType)
    $netTask = $asTaskGenericMethod.MakeGenericMethod($ResultType).Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    return $netTask.Result
}

function Invoke-AwaitWinRtAction {
    param($WinRtTask)
    $netTask = $asTaskActionMethod.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
}

# 4. 対象PDFの取得（未指定時はダイアログ選択）
if ([string]::IsNullOrWhiteSpace($PdfPath)) {
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = "余白を切り取るPDFファイルを選択してください"
    $dlg.Filter = "PDFファイル (*.pdf)|*.pdf"
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        Write-Host "キャンセルされました。" -ForegroundColor Yellow
        exit
    }
    $PdfPath = $dlg.FileName
}

if (-not (Test-Path -LiteralPath $PdfPath -PathType Leaf)) {
    throw "PDFファイルが見つかりません: $PdfPath"
}

$fullPdfPath = (Resolve-Path -LiteralPath $PdfPath).Path
$baseName = [System.IO.Path]::GetFileNameWithoutExtension($fullPdfPath)
if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $OutputDir = [System.IO.Path]::GetDirectoryName($fullPdfPath)
}
if (-not (Test-Path -LiteralPath $OutputDir -PathType Container)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

# 5. PDF読み込みとページ単位のレンダリング・余白トリミング
$storageFile = Invoke-AwaitWinRtOp `
    -WinRtTask ([Windows.Storage.StorageFile]::GetFileFromPathAsync($fullPdfPath)) `
    -ResultType ([Windows.Storage.StorageFile])

$pdfDoc = Invoke-AwaitWinRtOp `
    -WinRtTask ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($storageFile)) `
    -ResultType ([Windows.Data.Pdf.PdfDocument])

$pageCount = [int]$pdfDoc.PageCount
$scale = $Dpi / 72.0   # PDFの1pt = 1/72インチ

Write-Host "対象PDF : $fullPdfPath (全 $pageCount ページ / ${Dpi} DPI)" -ForegroundColor Cyan

for ($i = 0; $i -lt $pageCount; $i++) {
    $page = $null
    $memStream = $null
    $netStream = $null
    $srcBmp = $null
    $croppedBmp = $null

    try {
        $page = $pdfDoc.GetPage([uint32]$i)
        $renderOpt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
        $renderOpt.DestinationWidth  = [uint32][Math]::Round($page.Size.Width  * $scale)
        $renderOpt.DestinationHeight = [uint32][Math]::Round($page.Size.Height * $scale)

        $memStream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        Invoke-AwaitWinRtAction -WinRtTask ($page.RenderToStreamAsync($memStream, $renderOpt))

        $memStream.Seek(0)
        $netStream = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($memStream)
        $srcBmp = New-Object System.Drawing.Bitmap($netStream)

        $croppedBmp = [PdfImageCropper]::CropWhiteMargin($srcBmp, $WhiteThreshold, $MarginPx)

        $outName = if ($pageCount -eq 1) {
            "${baseName}_cropped.png"
        } else {
            "{0}_p{1:D2}_cropped.png" -f $baseName, ($i + 1)
        }
        $outPath = Join-Path $OutputDir $outName

        $croppedBmp.Save($outPath, [System.Drawing.Imaging.ImageFormat]::Png)
        Write-Host ("  [OK] Page {0}/{1}: {2}x{3} -> {4}x{5} | {6}" -f `
            ($i + 1), $pageCount, $srcBmp.Width, $srcBmp.Height, $croppedBmp.Width, $croppedBmp.Height, $outPath) -ForegroundColor Green
    }
    finally {
        if ($null -ne $croppedBmp) { $croppedBmp.Dispose() }
        if ($null -ne $srcBmp)     { $srcBmp.Dispose() }
        if ($null -ne $netStream)  { $netStream.Dispose() }
        if ($null -ne $memStream)  { $memStream.Dispose() }
        if ($null -ne $page)       { $page.Dispose() }
    }
}

Write-Host "変換が完了しました。" -ForegroundColor Cyan
