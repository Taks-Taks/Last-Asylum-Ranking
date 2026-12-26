# 공식 설치 파일 다운로드 + 검증 도우미 (실행.bat 이 호출합니다)
# 종료 코드: 0 성공 / 2 다운로드 실패 / 3 검증 실패(서명 또는 체크섬) / 4 허용되지 않은 주소
param([Parameter(Mandatory=$true)][string]$Url,[Parameter(Mandatory=$true)][string]$Out,[Parameter(Mandatory=$true)][string]$Signer,[string]$Sha256='')
$ErrorActionPreference='Stop'
try {
  $u=[Uri]$Url
  if($u.Scheme -ne 'https' -or @('www.python.org','dl.google.com') -notcontains $u.Host){ Write-Host "Blocked: only official https download hosts are allowed."; exit 4 }
  [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12
  $ProgressPreference='SilentlyContinue'
  if(Test-Path -LiteralPath $Out){ Remove-Item -LiteralPath $Out -Force }
  Invoke-WebRequest -Uri $Url -OutFile $Out -UseBasicParsing
  if((Get-Item -LiteralPath $Out).Length -lt 1MB){ throw 'Downloaded file is too small.' }
} catch {
  Write-Host ("Download failed: " + $_.Exception.Message)
  if(Test-Path -LiteralPath $Out){ Remove-Item -LiteralPath $Out -Force -ErrorAction SilentlyContinue }
  exit 2
}
try {
  if($Sha256){
    $h=(Get-FileHash -Algorithm SHA256 -LiteralPath $Out).Hash
    if($h -ne $Sha256.ToUpper()){ Write-Host "Checksum mismatch. The file was deleted."; Remove-Item -LiteralPath $Out -Force; exit 3 }
  }
  $sig=Get-AuthenticodeSignature -LiteralPath $Out
  if($sig.Status -ne 'Valid' -or -not $sig.SignerCertificate -or $sig.SignerCertificate.Subject -notmatch [regex]::Escape($Signer)){
    Write-Host ("Publisher signature check failed (status: " + $sig.Status + "). The file was deleted."); Remove-Item -LiteralPath $Out -Force; exit 3
  }
} catch {
  Write-Host ("Verification failed: " + $_.Exception.Message)
  if(Test-Path -LiteralPath $Out){ Remove-Item -LiteralPath $Out -Force -ErrorAction SilentlyContinue }
  exit 3
}
Write-Host "Download verified."
exit 0
