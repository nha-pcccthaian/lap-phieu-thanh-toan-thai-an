param([Parameter(Mandatory=$true)][string]$InputPath,[Parameter(Mandatory=$true)][string]$OutputPath)
$ErrorActionPreference='Stop'
$word=$null; $doc=$null
try {
  $word=New-Object -ComObject Word.Application
  $word.Visible=$false
  $doc=$word.Documents.Open((Resolve-Path -LiteralPath $InputPath).Path,$false,$true)
  $doc.SaveAs2([System.IO.Path]::GetFullPath($OutputPath),2)
  $doc.Close([ref]$false); $word.Quit()
} finally {
  if($doc -ne $null){[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)}
  if($word -ne $null){[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)}
}
