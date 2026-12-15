# compile_exe.ps1 - 一键重建 日志生成器.exe（路径全部相对本脚本所在目录）
# 用法：在源码目录执行 .\compile_exe.ps1
# 说明：exe 每次启动会全量释放 runtime，改 runtime\scripts 无效，必须改 scripts 后重建 exe
$ErrorActionPreference = 'Stop'
$Base = $PSScriptRoot                                    # 源码目录
$Src  = Join-Path $Base 'src'
$Deliv = Split-Path $Base -Parent                        # 交付目录（本目录）
$Csc  = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'

python (Join-Path $Base 'rebuild_payload.py')
if ($LASTEXITCODE -ne 0) { throw 'rebuild_payload.py failed' }

Push-Location $Src
try {
  & $Csc /target:winexe /nologo /out:日志生成器.exe /win32icon:app.ico /resource:payload.zip,payload.zip /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll LogGenerator.cs
  if ($LASTEXITCODE -ne 0) { throw 'csc compile failed' }
} finally { Pop-Location }

Copy-Item (Join-Path $Src '日志生成器.exe') (Join-Path $Deliv '日志生成器.exe') -Force
Write-Output 'OK: new exe copied to delivery dir'
Write-Output 'next: 按需重打交付 zip（本机交付脚本，不入库）'
