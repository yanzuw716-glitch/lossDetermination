# M5-BOM 项目环境一键启动
# 用法：powershell -ExecutionPolicy Bypass -File .\start.ps1

$ErrorActionPreference = 'Continue'
$ROOT = Split-Path -Parent $MyInvocation.MyCommand.Definition
$JH   = [Environment]::GetEnvironmentVariable('JAVA_HOME', 'User')
$JAVA = Join-Path $JH 'bin\java.exe'
$BASE = 'D:\dev'
$SRV  = "$BASE\yudao-cloud"

function Test-Port($p) {
  return (Get-NetTCPConnection -LocalPort $p -State Listen -ErrorAction SilentlyContinue) -ne $null
}

Write-Host '===== M5-BOM 环境启动 =====' -ForegroundColor Cyan

# 1. MySQL
$svc = Get-Service MySQL80 -ErrorAction SilentlyContinue
if ($svc -and $svc.Status -ne 'Running') {
  Write-Host '[1/8] 启动 MySQL80 ...'
  Start-Service MySQL80 -ErrorAction SilentlyContinue
} else { Write-Host '[1/8] MySQL80 已在运行' -ForegroundColor Green }

# 2. Redis
if (-not (Test-Port 6379)) {
  Write-Host '[2/8] 启动 Redis ...'
  Start-Process "$BASE\redis\redis-server.exe" -WindowStyle Hidden
} else { Write-Host '[2/8] Redis 已在运行' -ForegroundColor Green }

# 3. Nacos
if (-not (Test-Port 8848)) {
  Write-Host '[3/8] 启动 Nacos（standalone，约 20 秒）...'
  Start-Process "$BASE\nacos\bin\startup.cmd" -ArgumentList '-m','standalone' -WindowStyle Hidden
  Start-Sleep -Seconds 20
} else { Write-Host '[3/8] Nacos 已在运行' -ForegroundColor Green }

# 4. system-server（用户 / 登录 / 权限）
if (-not (Test-Port 48081)) {
  Write-Host '[4/8] 启动 system-server (48081) ...'
  Start-Process $JAVA -ArgumentList '-jar',"$SRV\yudao-module-system\yudao-module-system-server\target\yudao-module-system-server.jar",'--yudao.captcha.enable=false' -WindowStyle Hidden
  Start-Sleep -Seconds 25
} else { Write-Host '[4/8] system-server 已在运行' -ForegroundColor Green }

# 5. infra-server（操作日志 / 文件 / 定时任务底座）
if (-not (Test-Port 48082)) {
  Write-Host '[5/8] 启动 infra-server (48082) ...'
  Start-Process $JAVA -ArgumentList '-jar',"$SRV\yudao-module-infra\yudao-module-infra-server\target\yudao-module-infra-server.jar" -WindowStyle Hidden
  Start-Sleep -Seconds 15
} else { Write-Host '[5/8] infra-server 已在运行' -ForegroundColor Green }

# 6. m5-server（M5-BOM 业务模块）
if (-not (Test-Port 48095)) {
  Write-Host '[6/8] 启动 m5-server (48095) ...'
  Start-Process $JAVA -ArgumentList '-jar',"$SRV\yudao-module-m5\yudao-module-m5-server\target\yudao-module-m5-server.jar" -WindowStyle Hidden
  Start-Sleep -Seconds 10
} else { Write-Host '[6/8] m5-server 已在运行' -ForegroundColor Green }

# 7. gateway
if (-not (Test-Port 48080)) {
  Write-Host '[7/8] 启动 gateway (48080) ...'
  Start-Process $JAVA -ArgumentList '-jar',"$SRV\yudao-gateway\target\yudao-gateway.jar" -WindowStyle Hidden
} else { Write-Host '[7/8] gateway 已在运行' -ForegroundColor Green }

# 8. 前端
if (-not (Test-Port 80)) {
  Write-Host '[8/8] 启动前端 (80) ...'
  Start-Process powershell -WindowStyle Hidden -ArgumentList '-Command', "cd '$BASE\yudao-ui-admin-vue3'; pnpm dev"
} else { Write-Host '[8/8] 前端已在运行' -ForegroundColor Green }

Start-Sleep -Seconds 12
Write-Host ''
Write-Host '===== 访问地址 =====' -ForegroundColor Cyan
Write-Host '芋道后台     : http://127.0.0.1      (admin / admin123)'
Write-Host 'Nacos 控制台 : http://127.0.0.1:8848/nacos'
Write-Host ''
Write-Host '提示：后端冷启动约 40 秒；若登录后看不到 M5 菜单，请退出重新登录（菜单有缓存）。' -ForegroundColor Yellow
