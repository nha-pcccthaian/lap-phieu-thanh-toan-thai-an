param([Parameter(Mandatory=$true)][string]$ImagePath)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
function Await-WinRT($operation,$type) {
  $m=[System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.IsGenericMethodDefinition -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
  if(-not $m){ throw 'Không tìm thấy bộ chuyển WinRT async.' }
  $task=$m.MakeGenericMethod($type).Invoke($null,@($operation)); try {
    $task.Wait()
  } catch { throw $task.Exception.InnerException.ToString() }
  return $task.Result
}
$storageFileType=[Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]
$streamType=[Windows.Storage.Streams.IRandomAccessStream,Windows.Storage.Streams,ContentType=WindowsRuntime]
$decoderType=[Windows.Graphics.Imaging.BitmapDecoder,Windows.Graphics.Imaging,ContentType=WindowsRuntime]
$softwareBitmapType=[Windows.Graphics.Imaging.SoftwareBitmap,Windows.Graphics.Imaging,ContentType=WindowsRuntime]
$ocrEngineType=[Windows.Media.Ocr.OcrEngine,Windows.Media.Ocr,ContentType=WindowsRuntime]
$file=Await-WinRT ($storageFileType::GetFileFromPathAsync((Resolve-Path -LiteralPath $ImagePath).Path)) $storageFileType
$stream=Await-WinRT ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) $streamType
$decoder=Await-WinRT ($decoderType::CreateAsync($stream)) $decoderType
$bitmap=Await-WinRT ($decoder.GetSoftwareBitmapAsync()) $softwareBitmapType
$engine=$ocrEngineType::TryCreateFromUserProfileLanguages()
if($null -eq $engine){ throw 'Windows chưa có gói ngôn ngữ OCR phù hợp.' }
$result=Await-WinRT ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult,Windows.Media.Ocr,ContentType=WindowsRuntime])
[Console]::OutputEncoding=[System.Text.UTF8Encoding]::new()
$result.Text

