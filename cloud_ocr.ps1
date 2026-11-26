Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Runtime.WindowsRuntime
Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class CloudScreen {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT rect);
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
}
'@
[void][CloudScreen]::SetProcessDPIAware()
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.DataWriter, Windows.Storage.Streams, ContentType=WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
$asTask = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
function Await($Operation, $Type) {
    $task = $asTask.MakeGenericMethod($Type).Invoke($null, @($Operation))
    $task.Wait()
    return $task.Result
}
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$language = [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages | Where-Object { $_.LanguageTag -match '^zh' } | Select-Object -First 1
$engine = if ($language) { [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($language) } else { $null }
if ($null -eq $engine) { [Console]::WriteLine('NO_OCR'); exit 1 }
[Console]::WriteLine('READY')
while ($request = [Console]::ReadLine()) {
    try {
        $h = [IntPtr]::new([long]$request)
        $rect = New-Object CloudScreen+RECT
        if ([CloudScreen]::GetForegroundWindow() -ne $h -or -not [CloudScreen]::GetWindowRect($h, [ref]$rect)) { [Console]::WriteLine('{"visible":false}'); continue }
        $width = $rect.Right - $rect.Left; $height = $rect.Bottom - $rect.Top
        if ($width -le 0 -or $height -le 0) { [Console]::WriteLine('{"visible":false}'); continue }
        $image = New-Object System.Drawing.Bitmap $width, $height
        $graphics = [System.Drawing.Graphics]::FromImage($image)
        $graphics.CopyFromScreen($rect.Left, $rect.Top, 0, 0, $image.Size)
        $captured = [System.Diagnostics.Stopwatch]::GetTimestamp() / [double][System.Diagnostics.Stopwatch]::Frequency
        $graphics.Dispose()
        $memory = New-Object System.IO.MemoryStream
        $image.Save($memory, [System.Drawing.Imaging.ImageFormat]::Png); $image.Dispose()
        $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        $writer = New-Object Windows.Storage.Streams.DataWriter $stream
        $writer.WriteBytes($memory.ToArray()); $memory.Dispose()
        [void](Await ($writer.StoreAsync()) ([uint32])); [void]$writer.DetachStream(); $writer.Dispose(); $stream.Seek(0)
        $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        $lines = @($result.Lines | ForEach-Object { $words = @($_.Words); if ($words.Count) { @{ text = $_.Text; y = [double]$words[0].BoundingRect.Y } } })
        $bitmap.Dispose(); $stream.Dispose()
        $response = @{ visible = $true; captured = $captured; height = $height; lines = $lines } | ConvertTo-Json -Depth 5 -Compress
        [Console]::WriteLine($response)
    } catch { [Console]::WriteLine('{"error":true}') }
}
