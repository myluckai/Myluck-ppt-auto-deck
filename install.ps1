<#
.SYNOPSIS
  一键安装 Myluck-ppt-auto-deck（Windows）
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\install.ps1
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target all -DryRun
#>
param(
  [ValidateSet('claude', 'agents', 'cursor', 'all')]
  [string]$Target = 'claude',
  [string]$Dest = '',
  [switch]$Deps,
  [switch]$DryRun,
  [Parameter(ValueFromRemainingArguments = $true)]
  [string[]]$Rest
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

foreach ($arg in $Rest) {
  if ($arg -eq '--dry-run') { $DryRun = $true }
  elseif ($arg -eq '--deps') { $Deps = $true }
  else { Write-Host "错误：不认识的参数 $arg"; exit 2 }
}

$Name = 'Myluck-ppt-auto-deck'
$Src = $PSScriptRoot
$Items = @('SKILL.md', 'README.md', 'PROMPT_新手直接复制版.md', 'LICENSE', 'requirements.txt', 'scripts', 'examples')
if (-not (Test-Path -LiteralPath (Join-Path $Src 'SKILL.md'))) {
  Write-Host '错误：请在完整的仓库目录里运行本脚本'
  exit 2
}

$UserHome = if ($env:USERPROFILE) { $env:USERPROFILE } else { $HOME }
if ($Dest) { $Roots = @($Dest) }
elseif ($Target -eq 'all') { $Roots = 'claude', 'agents', 'cursor' | ForEach-Object { Join-Path $UserHome ".$_\skills" } }
else { $Roots = @(Join-Path $UserHome ".$Target\skills") }

foreach ($Root in $Roots) {
  $Dir = Join-Path $Root $Name
  $Exists = Test-Path -LiteralPath $Dir
  if ($Exists -and ((Resolve-Path -LiteralPath $Dir).ProviderPath.TrimEnd('\') -eq $Src.TrimEnd('\'))) {
    Write-Host "已在目标位置，无需安装：$Dir"
    continue
  }
  $BackupRoot = Join-Path (Split-Path -Parent ([System.IO.Path]::GetFullPath($Root))) 'skills-backup'
  if ($DryRun) {
    Write-Host "[演练] 将安装到：$Dir"
    if ($Exists) { Write-Host "[演练] 已有同名 Skill，会先备份到：$BackupRoot" }
    foreach ($Item in $Items) { Write-Host "[演练]   复制 $Item" }
    continue
  }
  if ($Exists) {
    $Backup = Join-Path $BackupRoot ('{0}-{1}-{2}' -f $Name, (Get-Date -Format 'yyyyMMdd-HHmmss'), $PID)
    New-Item -ItemType Directory -Force -Path $BackupRoot | Out-Null
    Move-Item -LiteralPath $Dir -Destination $Backup
    Write-Host "旧版本已备份到：$Backup"
  }
  New-Item -ItemType Directory -Force -Path $Dir | Out-Null
  foreach ($Item in $Items) {
    Copy-Item -LiteralPath (Join-Path $Src $Item) -Destination $Dir -Recurse -Force
  }
  Get-ChildItem -LiteralPath $Dir -Recurse -Directory -Filter '__pycache__' | Remove-Item -Recurse -Force
  Write-Host "安装完成：$Dir"
}

if ($Deps) {
  if ($DryRun) { Write-Host '[演练] 将运行：python -m pip install -r requirements.txt' }
  else {
    $Py = Get-Command python, py -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $Py) { Write-Host '错误：没有找到 Python，请先安装 Python 3.9 或更高版本'; exit 2 }
    & $Py.Source -m pip install -r (Join-Path $Src 'requirements.txt')
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
  }
}

if ($DryRun) { Write-Host '演练结束，没有写入任何文件。' }
else { Write-Host "重启 AI 工具后，直接说出需求即可触发 $Name。" }
exit 0
