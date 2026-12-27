@chcp 65001 >nul & cd /d "%~dp0" & set "SYNC_BAT=%~f0" & powershell -NoProfile -ExecutionPolicy Bypass -Command "$t=[IO.File]::ReadAllText($env:SYNC_BAT); Invoke-Expression $t.Substring($t.IndexOf('#PS'+'-START'))" & echo. & pause & exit /b
#PS-START
[Console]::OutputEncoding = New-Object Text.UTF8Encoding $false
$Name = 'landscape_calculate'
$Confirm = $true   # $true：上傳前先問 Y/N（公開專案用）

function Sync-Repo {
  Write-Host "=== ${Name}：同步到 GitHub ==="
  if (-not (Get-Command git -ErrorAction SilentlyContinue)) { Write-Host '[錯誤] 這台電腦沒有安裝 Git'; return }
  $base = git merge-base HEAD '@{u}'
  if ($LASTEXITCODE -ne 0 -or -not $base) { Write-Host '[錯誤] 這個資料夾沒有連到 GitHub，或上次的合併還沒處理完'; return }

  # 1. 把這台的改動加進來
  git -c core.safecrlf=false add -A
  if ($LASTEXITCODE -ne 0) { Write-Host '[錯誤] 無法讀取改動，沒有上傳任何東西'; return }

  # 2. 安全檢查：金鑰類檔案不可以上傳
  $files = @(git -c core.quotepath=false diff --cached --name-only --no-renames --diff-filter=d $base)
  if ($LASTEXITCODE -ne 0) { git reset -q; Write-Host '[錯誤] 安全檢查失敗，沒有上傳任何東西'; return }
  $secret = @($files | Where-Object { $_ -match 'serviceAccount|adminsdk|\.pem"?$|\.key"?$|\.env(\.local)?"?$' })
  if ($secret.Count) {
    git reset -q
    Write-Host '[停止] 有疑似金鑰的檔案，沒有上傳任何東西：'
    $secret | ForEach-Object { Write-Host "  $_" }
    Write-Host '請把這些檔案移出資料夾，或加進 .gitignore'
    return
  }

  # 3. 列出要上傳的檔案，公開專案要先確認
  $list = @(git -c core.quotepath=false diff --cached --name-status $base)
  if ($list.Count) {
    Write-Host "`n這次要上傳的檔案："
    $list | ForEach-Object { Write-Host "  $_" }
    if ($Confirm) {
      Write-Host "`n[注意] 這是公開專案，上傳後任何人都看得到"
      if ((Read-Host '輸入 Y 上傳，其他鍵取消') -ne 'Y') {
        git reset -q
        Write-Host '已取消，沒有上傳任何東西，你的檔案都還在'
        return
      }
    }
    git diff --cached --quiet
    if ($LASTEXITCODE -ne 0) {
      git commit -q -m "sync: $(Get-Date -Format 'yyyy-MM-dd HH:mm') ($env:COMPUTERNAME)"
      if ($LASTEXITCODE -ne 0) { Write-Host '[錯誤] commit 失敗，沒有上傳任何東西'; return }
    }
  } else { Write-Host '這台沒有新的改動' }

  # 4. 先拿 GitHub 上的新版本，再上傳
  Write-Host "`n正在下載 GitHub 上的新版本..."
  git pull --rebase
  if ($LASTEXITCODE -ne 0) {
    if ((Test-Path .git/rebase-merge) -or (Test-Path .git/rebase-apply)) { git rebase --abort }
    Write-Host '[錯誤] 下載失敗，沒有上傳。你的修改還在這台電腦上'
    Write-Host '       如果上面有 CONFLICT，代表兩邊改到同一個地方，需要手動合併'
    return
  }
  Write-Host '正在上傳...'
  git push
  if ($LASTEXITCODE -ne 0) { Write-Host '[錯誤] 上傳失敗，看上面的訊息' } else { Write-Host '[完成] 這台和 GitHub 已經一致' }
}
Sync-Repo
