param([Parameter(Mandatory=$true)][string]$Original,[Parameter(Mandatory=$true)][string]$Workbook)
$ErrorActionPreference='Stop'
$part='xl/vbaProject.bin'
function ReadPart([string]$file){
  $zip=[IO.Compression.ZipFile]::OpenRead($file)
  try{
    $entry=$zip.GetEntry($part);if(!$entry){throw "VBA missing in $file"}
    $s=$entry.Open();$ms=[IO.MemoryStream]::new()
    try{$s.CopyTo($ms);return ,$ms.ToArray()}finally{$s.Dispose();$ms.Dispose()}
  }finally{$zip.Dispose()}
}
[byte[]]$bytes=ReadPart $Original
$zip=[IO.Compression.ZipFile]::Open($Workbook,[IO.Compression.ZipArchiveMode]::Update)
try{
  $entry=$zip.GetEntry($part);if(!$entry){throw 'VBA missing in candidate'}
  $entry.Delete()
  $entry=$zip.CreateEntry($part,[IO.Compression.CompressionLevel]::Optimal)
  $s=$entry.Open();try{$s.Write($bytes,0,$bytes.Length)}finally{$s.Dispose()}
}finally{$zip.Dispose()}
[byte[]]$new=ReadPart $Workbook
$oldDigest=[Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
$newDigest=[Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($new))
if($oldDigest -ne $newDigest){throw 'VBA preservation mismatch'}
Write-Host "VBA_PRESERVED $newDigest"
