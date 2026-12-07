# ==============================================================================
# HTML プレビューグリッド 自動キャプチャ＆余白トリミング → PNG 出力 (PowerShell 5.1)
<#
  ・Windows標準の Microsoft Edge（ヘッドレス撮影モード）と .NET（System.Drawing）を組み合わせ、
  外部ツール不要で「プレビューHTMLの自動描画 → 背景余白の自動トリミング → PNG保存」を行う。
  ・HTMLは背景色が白ではなくグレー系（#e2e8f0）のため、画像の左上角から背景色を自動判別して不要な余白をカットし、
  カード群（影を含む）の周囲へ均等な余白を残して PNG 出力する。

  ・パラメータ調整の目安
    -ViewportWidth   現在の4列設定（width: 1600px）が左右に余裕を持って収まる幅。列数をさらに増やす場合のみ拡大する。
    -ViewportHeight	 4列×2行（8カード）なら余裕で収まる。カードが3〜4行以上に増えて下端が見切れる場合は 3000 等へ増やす。
    -Scale           1.0 で HTML の設定幅そのまま出力。文字をさらにくっきりさせたい場合は 1.5 や 2.0 を指定する。
    -MarginPx        元の body { padding: 20px; } と同じ余白幅を上下左右に均等付与する。
    -ColorTolerance	 カードの box-shadow（影）を残すための許容値。影の端までぴったり切りたい場合は 10〜15 に上げる。
    -WaitMs          <embed>プレビューのように外部・プラグイン描画に少し時間がかかる場合などは、大きく設定する。
#>
# ==============================================================================
param(
    [string]$HtmlPath = "",        # ◆対象HTMLパス　（●省略時はファイル選択ダイアログを表示）
    [string]$OutputDir = "",       # ◆出力先フォルダ（●省略時はHTMLと同じフォルダ） ※上書き保存、ファイル名に_croppedを付加
    [int]$ViewportWidth = 1800,    # 撮影時の仮想ブラウザ幅(px) ※grid幅(1600px)より広めに設定
    [int]$ViewportHeight = 2000,   # 撮影時の仮想ブラウザ高さ(px) ※行数が多い場合は増やす
    [double]$Scale = 1.0,          # ◆解像度倍率 (1.0=等倍, 1.5〜2.0=高精細)
    [int]$MarginPx = 5,            # ◆切り抜き後に周囲へ均等に残す背景余白(px)
    [int]$ColorTolerance = 5,      # 背景色とみなすRGB許容誤差 (0〜255)
    [int]$WaitMs = 3000            # iframe・JS描画の完了待ち時間(ms)
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms

# 1. 高速トリミング用 C# ヘルパー (左上ピクセル色を背景基準色として自動切り抜き)
if (-not ("HtmlGridImageCropper" -as [type])) {
    Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

public static class HtmlGridImageCropper
{
    public static Bitmap CropByBackgroundColor(Bitmap source, int tolerance, int marginPx)
    {
        int w = source.Width;
        int h = source.Height;
        Rectangle fullRect = new Rectangle(0, 0, w, h);
        BitmapData data = source.LockBits(fullRect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        int minX = w, minY = h, maxX = -1, maxY = -1;
        byte bgR = 255, bgG = 255, bgB = 255;

        try
        {
            int stride = Math.Abs(data.Stride);
            byte[] pixels = new byte[stride * h];
            Marshal.Copy(data.Scan0, pixels, 0, pixels.Length);

            // 左上角 (0, 0) の色をページ背景色として自動取得
            bgB = pixels[0];
            bgG = pixels[1];
            bgR = pixels[2];

            for (int y = 0; y < h; y++)
            {
                int rowOffset = y * stride;
                for (int x = 0; x < w; x++)
                {
                    int idx = rowOffset + (x * 4);
                    byte b = pixels[idx];
                    byte g = pixels[idx + 1];
                    byte r = pixels[idx + 2];

                    if (Math.Abs(r - bgR) > tolerance ||
                        Math.Abs(g - bgG) > tolerance ||
                        Math.Abs(b - bgB) > tolerance)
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

        // 背景色のみの場合は元画像をそのまま複製して返す
        if (maxX < minX || maxY < minY)
        {
            return new Bitmap(source);
        }

        int contentW = maxX - minX + 1;
        int contentH = maxY - minY + 1;
        int outW = contentW + (marginPx * 2);
        int outH = contentH + (marginPx * 2);

        Color bgColor = Color.FromArgb(255, bgR, bgG, bgB);
        Bitmap result = new Bitmap(outW, outH, PixelFormat.Format32bppArgb);
        using (Graphics gr = Graphics.FromImage(result))
        {
            gr.Clear(bgColor);
            gr.DrawImage(
                source,
                new Rectangle(marginPx, marginPx, contentW, contentH),
                new Rectangle(minX, minY, contentW, contentH),
                GraphicsUnit.Pixel
            );
        }
        return result;
    }
}
"@
}

# 2. Microsoft Edge (msedge.exe) の自動検出
$edgeCandidates = @(
    "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
    "${env:ProgramFiles}\Microsoft\Edge\Application\msedge.exe",
    "${env:LOCALAPPDATA}\Microsoft\Edge\Application\msedge.exe"
)
$edgeExe = $edgeCandidates | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
if ([string]::IsNullOrWhiteSpace($edgeExe)) {
    $cmd = Get-Command "msedge.exe" -ErrorAction SilentlyContinue
    if ($null -ne $cmd) { $edgeExe = $cmd.Source }
}
if ([string]::IsNullOrWhiteSpace($edgeExe)) {
    throw "Microsoft Edge (msedge.exe) が見つかりませんでした。"
}

# 3. 対象HTMLの取得（未指定時はダイアログ選択）
if ([string]::IsNullOrWhiteSpace($HtmlPath)) {
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = "キャプチャするプレビューHTMLファイルを選択してください"
    $dlg.Filter = "HTMLファイル (*.html;*.htm)|*.html;*.htm"
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        Write-Host "キャンセルされました。" -ForegroundColor Yellow
        exit
    }
    $HtmlPath = $dlg.FileName
}

if (-not (Test-Path -LiteralPath $HtmlPath -PathType Leaf)) {
    throw "HTMLファイルが見つかりません: $HtmlPath"
}

$fullHtmlPath = (Resolve-Path -LiteralPath $HtmlPath).Path
$baseName = [System.IO.Path]::GetFileNameWithoutExtension($fullHtmlPath)
if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $OutputDir = [System.IO.Path]::GetDirectoryName($fullHtmlPath)
}
if (-not (Test-Path -LiteralPath $OutputDir -PathType Container)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

$fileUri = ([System.Uri]$fullHtmlPath).AbsoluteUri
$outPath = Join-Path $OutputDir "${baseName}_cropped.png"

# 一時プロファイル・一時キャプチャ保存先（通常起動中のEdgeと干渉させない）
$workDir = Join-Path $env:TEMP ("EdgeGridCapture_" + [Guid]::NewGuid().ToString("N"))
$tempProfileDir = Join-Path $workDir "Profile"
$tempPngPath = Join-Path $workDir "raw_capture.png"
New-Item -ItemType Directory -Path $tempProfileDir -Force | Out-Null

$srcBmp = $null
$croppedBmp = $null

try {
    Write-Host "対象HTML : $fullHtmlPath" -ForegroundColor Cyan
    Write-Host "Edgeヘッドレス撮影中 (${ViewportWidth}x${ViewportHeight}, Scale=${Scale}, Wait=${WaitMs}ms)..." -ForegroundColor Cyan

    $edgeArgs = @(
        "--headless"
        "--disable-gpu"
        "--hide-scrollbars"
        "--allow-file-access-from-files"
        "--force-device-scale-factor=$Scale"
        "--window-size=$ViewportWidth,$ViewportHeight"
        "--virtual-time-budget=$WaitMs"
        "--user-data-dir=`"$tempProfileDir`""
        "--screenshot=`"$tempPngPath`""
        "`"$fileUri`""
    ) -join " "

    $proc = Start-Process -FilePath $edgeExe -ArgumentList $edgeArgs -Wait -NoNewWindow -PassThru
    if (-not (Test-Path -LiteralPath $tempPngPath -PathType Leaf)) {
        throw "キャプチャ画像の生成に失敗しました (ExitCode: $($proc.ExitCode))"
    }

    # 背景色基準で自動トリミングし、周囲に均等余白(MarginPx)を付与して保存
    $srcBmp = New-Object System.Drawing.Bitmap($tempPngPath)
    $scaledMargin = [int][Math]::Round($MarginPx * $Scale)
    $croppedBmp = [HtmlGridImageCropper]::CropByBackgroundColor($srcBmp, $ColorTolerance, $scaledMargin)
    $croppedBmp.Save($outPath, [System.Drawing.Imaging.ImageFormat]::Png)

    Write-Host ("  [OK] 変換完了: {0}x{1} -> {2}x{3} | {4}" -f `
        $srcBmp.Width, $srcBmp.Height, $croppedBmp.Width, $croppedBmp.Height, $outPath) -ForegroundColor Green
}
finally {
    if ($null -ne $croppedBmp) { $croppedBmp.Dispose() }
    if ($null -ne $srcBmp)     { $srcBmp.Dispose() }
    Start-Sleep -Milliseconds 200
    if (Test-Path -LiteralPath $workDir) {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host "変換が完了しました。" -ForegroundColor Cyan
