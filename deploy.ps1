# ============================================================
#  deploy.ps1 — อัปเดต GitHub + Apps Script (deploy) อัตโนมัติ
#  วิธีใช้:  powershell -ExecutionPolicy Bypass -File deploy.ps1
#
#  หลักการ: push โค้ด -> สร้าง version ใหม่ -> ชี้ deployment เดิม
#  ไปที่ version ใหม่ (URL ของเว็บแอปคงเดิม ไม่ต้องแก้ index.html)
# ============================================================
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $Root

# Deployment ID ที่ใช้งานจริง (URL คงเดิม = .../s/AKfycbxnmbY96u9qCj0dBzPBJK9glPlcibkDkD1r4p1i6tW9vkoAotX0LVpCHE-1-guglsCohw/exec)
$DeploymentId = 'AKfycbxnmbY96u9qCj0dBzPBJK9glPlcibkDkD1r4p1i6tW9vkoAotX0LVpCHE-1-guglsCohw'
$WebAppURL = 'https://script.google.com/macros/s/' + $DeploymentId + '/exec'
$CommitMsg = "อัปเดตอัตโนมัติ " + (Get-Date -Format 'yyyy-MM-dd HH:mm')

Write-Host "`n=== 1/4 ตรวจสอบ syntax ===" -ForegroundColor Cyan
$html = Get-Content "$Root\index.html" -Raw
$matches = [regex]::Matches($html, '<script>([\s\S]*?)</script>')
$m = if ($matches.Count -gt 0) { $matches[$matches.Count - 1] } else { $null }
if (-not $m) { throw "ไม่พบ inline app script ใน index.html" }
$tmp = Join-Path $env:TEMP "deploy_check.js"
$m.Groups[1].Value | Set-Content $tmp -Encoding UTF8
node --check $tmp; if ($LASTEXITCODE -ne 0) { throw "index.html JS syntax ผิด!" }
node --check "$Root\apps-script\auth.js"; if ($LASTEXITCODE -ne 0) { throw "auth.js syntax ผิด!" }
node "$Root\tests\auth_api_test.cjs"; if ($LASTEXITCODE -ne 0) { throw "ทดสอบสิทธิ์ API ไม่ผ่าน!" }
node --check "$Root\apps-script\รหัส.js"; if ($LASTEXITCODE -ne 0) { throw "รหัส.js syntax ผิด!" }
Write-Host "Syntax ผ่านเรียบร้อย" -ForegroundColor Green

Write-Host "`n=== 2/4 Commit + Push GitHub ===" -ForegroundColor Cyan
git add -A
$changed = (git status --short | Measure-Object -Line).Lines
if ($changed -gt 0) {
  git commit -m $CommitMsg
  git push origin main
  Write-Host "GitHub อัปเดตเรียบร้อย ($changed ไฟล์)" -ForegroundColor Green
} else {
  Write-Host "ไม่มีไฟล์เปลี่ยนแปลง - ข้าม commit/push" -ForegroundColor Yellow
}

Write-Host "`n=== 3/4 Push โค้ดขึ้น Apps Script + สร้าง version ===" -ForegroundColor Cyan
clasp push -f
if ($LASTEXITCODE -ne 0) { throw "clasp push ล้มเหลว!" }

# สร้าง version ใหม่จากโค้ดที่เพิ่ง push (จับเลข version จากผลลัพธ์)
$verOut = clasp version "auto $CommitMsg" 2>&1
Write-Host $verOut
$verNum = ($verOut | Select-String '(\d+)' | ForEach-Object { $_.Matches[0].Value } | Select-Object -First 1)
if (-not $verNum) { $verNum = 'HEAD' }

# ชี้ deployment เดิมไปที่ version ใหม่ (URL คงเดิม) — clasp 3.x ใช้ redeploy
clasp redeploy $DeploymentId -V $verNum
if ($LASTEXITCODE -ne 0) { throw "clasp deploy ล้มเหลว!" }
Write-Host "Deploy version $verNum เรียบร้อย (URL คงเดิม)" -ForegroundColor Green

Write-Host "`n=== 4/4 ตรวจสอบเว็บแอป ===" -ForegroundColor Cyan
Write-Host "URL: $WebAppURL" -ForegroundColor Green
try {
  $r = Invoke-WebRequest -Uri $WebAppURL -Method Post `
    -Body '{"action":"getTadikaList"}' `
    -ContentType 'text/plain;charset=utf-8' -TimeoutSec 30 -UseBasicParsing
  Write-Host "เว็บแอปตอบกลับ: $($r.StatusCode)" -ForegroundColor Green
  Write-Host ($r.Content.Substring(0, [Math]::Min(150, $r.Content.Length)))
} catch {
  Write-Host "ครั้งแรกหลัง deploy อาจ timeout (Apps Script กำลัง build) - ลองใหม่อีกครั้ง" -ForegroundColor Yellow
}

Write-Host "`n=== เสร็จสิ้น (ระบบเป็นปัจจุบันแล้ว) ===" -ForegroundColor Green
