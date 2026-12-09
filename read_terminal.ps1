param([Int64]$WindowHandle=0, [string]$ImagePath='')
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Runtime.WindowsRuntime
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public class TerminalCapture {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint flags);
  [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
}
'@
$null = [TerminalCapture]::SetProcessDPIAware()
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrResult, Windows.Foundation, ContentType=WindowsRuntime]
$asTask = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
} | Select-Object -First 1
function Await-Result($Operation, $ResultType) {
    $task = $asTask.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
    if (-not $task.Wait(12000)) { throw 'OCR_TIMEOUT' }
    return $task.Result
}
$hwnd = [IntPtr]$WindowHandle
$graphics = $null
if ($ImagePath) {
    if ($WindowHandle -ne 0) { throw 'AMBIGUOUS_SOURCE' }
    $bitmap = New-Object System.Drawing.Bitmap([System.IO.Path]::GetFullPath($ImagePath))
} else {
    if (-not [TerminalCapture]::IsWindow($hwnd) -or [TerminalCapture]::IsIconic($hwnd)) { throw 'TERMINAL_NOT_VISIBLE' }
    $rect = New-Object TerminalCapture+RECT
    if (-not [TerminalCapture]::GetWindowRect($hwnd, [ref]$rect)) { throw 'CAPTURE_FAILED' }
    $width = $rect.Right - $rect.Left
    $height = $rect.Bottom - $rect.Top
    if ($width -lt 100 -or $height -lt 100 -or $width -gt 6000 -or $height -gt 6000) { throw 'INVALID_SIZE' }
    $bitmap = New-Object System.Drawing.Bitmap($width, $height)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
}
$stream = New-Object System.IO.MemoryStream
$software = $null
$random = $null
$method = 'arquivo'
try {
    if ($null -ne $graphics) {
        if ([TerminalCapture]::GetForegroundWindow() -eq $hwnd) {
            # A janela do terminal está em primeiro plano: ler os pixels visíveis.
            # PrintWindow pode retornar sucesso com uma área preta em emuladores.
            $graphics.CopyFromScreen($rect.Left, $rect.Top, 0, 0, $bitmap.Size)
            if ([TerminalCapture]::GetForegroundWindow() -ne $hwnd) { throw 'FOCUS_CHANGED' }
            $method = 'janela visivel'
        } else {
            $dc = $graphics.GetHdc()
            try {
                $captured = [TerminalCapture]::PrintWindow($hwnd, $dc, 0)
                if (-not $captured) { $captured = [TerminalCapture]::PrintWindow($hwnd, $dc, 2) }
                if (-not $captured) { throw 'CAPTURE_FAILED' }
            } finally { $graphics.ReleaseHdc($dc) }
            $method = 'janela em segundo plano'
        }
    }
    $bitmap.Save($stream, [System.Drawing.Imaging.ImageFormat]::Png)
    $stream.Position = 0
    $random = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($stream)
    $decoder = Await-Result ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($random)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $software = Await-Result ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    if ($null -eq $engine) { throw 'OCR_LANGUAGE_UNAVAILABLE' }
    $result = Await-Result ($engine.RecognizeAsync($software)) ([Windows.Media.Ocr.OcrResult])
    # Apenas memória: a imagem serve para diagnóstico local sob demanda.
    @{ text=$result.Text; method=$method; image=[Convert]::ToBase64String($stream.ToArray()) } | ConvertTo-Json -Compress
} finally {
    if ($null -ne $software) { $software.Dispose() }
    if ($null -ne $random) { $random.Dispose() }
    $stream.Dispose()
    if ($null -ne $graphics) { $graphics.Dispose() }
    $bitmap.Dispose()
}
