# ==============================================================================
# AUTO DEPLOY SCRIPT: Local Workspace -> GitHub -> VPS Production
# ==============================================================================

$ErrorActionPreference = 'Stop'

$SourceDir = 'D:\APLIKASI\DASHBOARD OFF'
$RepoDir   = 'D:\APLIKASI\MD-MKT-Dashboard'
$VpsHost   = 'root@217.217.46.140'
$VpsDir    = '/var/www/MD-MKT-Dashboard'
$Pm2App    = 'dashboard-sales'
$AppUrl    = 'http://217.217.46.140:30006'

function Write-Step($num, $text) {
    Write-Host ""
    Write-Host "============================================================" -ForegroundColor DarkCyan
    Write-Host " [$num] $text" -ForegroundColor Cyan
    Write-Host "============================================================" -ForegroundColor DarkCyan
}

function Find-GitExe {
    $cmd = Get-Command git -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }

    $fixedPaths = @(
        'C:\Program Files\Git\cmd\git.exe',
        'C:\Program Files (x86)\Git\cmd\git.exe'
    )
    foreach ($p in $fixedPaths) {
        if (Test-Path $p) { return $p }
    }

    # Cari git bawaan GitHub Desktop (ambil versi terbaru)
    $ghDesktopRoot = Join-Path $env:LOCALAPPDATA 'GitHubDesktop'
    if (Test-Path $ghDesktopRoot) {
        $found = Get-ChildItem -Path $ghDesktopRoot -Directory -Filter 'app-*' -ErrorAction SilentlyContinue |
            Sort-Object Name -Descending |
            ForEach-Object { Join-Path $_.FullName 'resources\app\git\cmd\git.exe' } |
            Where-Object { Test-Path $_ } |
            Select-Object -First 1
        if ($found) { return $found }
    }

    return $null
}

Write-Host ""
Write-Host "  MD & MKT DASHBOARD - AUTO UPDATE KE VPS" -ForegroundColor Yellow
Write-Host "  Sumber : $SourceDir" -ForegroundColor Gray
Write-Host "  Repo   : $RepoDir" -ForegroundColor Gray
Write-Host "  VPS    : $VpsHost ($VpsDir)" -ForegroundColor Gray

# Validasi folder
if (-not (Test-Path $SourceDir)) {
    Write-Host "[ERROR] Folder sumber tidak ditemukan: $SourceDir" -ForegroundColor Red
    exit 1
}
if (-not (Test-Path $RepoDir)) {
    Write-Host "[ERROR] Folder repo GitHub tidak ditemukan: $RepoDir" -ForegroundColor Red
    exit 1
}

# ------------------------------------------------------------------------------
# STEP 1: Sinkronisasi file kode lokal -> folder repo GitHub (aman, tanpa .env/.git)
# ------------------------------------------------------------------------------
Write-Step "1/3" "Menyalin file terbaru ke folder repo GitHub..."

$foldersToSync = @('src', 'server', 'public', 'api', 'scripts')
foreach ($folder in $foldersToSync) {
    $srcPath = Join-Path $SourceDir $folder
    $dstPath = Join-Path $RepoDir $folder
    if (Test-Path $srcPath) {
        Write-Host "  -> Sync folder: $folder" -ForegroundColor Gray
        & robocopy $srcPath $dstPath /MIR /NFL /NDL /NJH /NJS /NP | Out-Null
        if ($LASTEXITCODE -ge 8) {
            Write-Host "[ERROR] Robocopy gagal pada folder '$folder' (exit code: $LASTEXITCODE)" -ForegroundColor Red
            exit 1
        }
    }
}

$rootFilesToSync = @(
    'server.ts',
    'index.html',
    'package.json',
    'package-lock.json',
    'tsconfig.json',
    'vite.config.ts',
    'eslint.config.mjs',
    '.gitignore',
    'AGENTS.md'
)
foreach ($file in $rootFilesToSync) {
    $srcFile = Join-Path $SourceDir $file
    if (Test-Path $srcFile) {
        Copy-Item -Path $srcFile -Destination (Join-Path $RepoDir $file) -Force
    }
}
Write-Host "  [OK] Sinkronisasi file lokal selesai." -ForegroundColor Green

# ------------------------------------------------------------------------------
# STEP 2: Git Commit & Push ke GitHub
# ------------------------------------------------------------------------------
Write-Step "2/3" "Commit & Push perubahan ke GitHub..."

$gitExe = Find-GitExe
$pushedAutomatically = $false

if ($gitExe) {
    Write-Host "  -> Git ditemukan: $gitExe" -ForegroundColor Gray
    Push-Location $RepoDir
    try {
        $status = & $gitExe status --porcelain
        if ([string]::IsNullOrWhiteSpace(($status -join ''))) {
            Write-Host "  [INFO] Tidak ada perubahan baru di repo lokal. Lanjut update VPS..." -ForegroundColor Yellow
            $pushedAutomatically = $true
        } else {
            Write-Host "  File yang berubah:" -ForegroundColor Gray
            $status | Select-Object -First 20 | ForEach-Object { Write-Host "    $_" -ForegroundColor DarkGray }
            if ($status.Count -gt 20) {
                Write-Host "    ... dan $($status.Count - 20) file lainnya" -ForegroundColor DarkGray
            }

            $defaultMsg = "Update dashboard $(Get-Date -Format 'yyyy-MM-dd HH:mm')"
            Write-Host ""
            $userMsg = Read-Host "  Pesan commit (langsung tekan Enter untuk '$defaultMsg')"
            $commitMsg = if ([string]::IsNullOrWhiteSpace($userMsg)) { $defaultMsg } else { $userMsg.Trim() }

            & $gitExe add -A
            & $gitExe commit -m $commitMsg
            if ($LASTEXITCODE -ne 0) {
                Write-Host "  [PERINGATAN] Git commit gagal." -ForegroundColor Yellow
            } else {
                Write-Host "  -> Mengirim ke GitHub (git push)..." -ForegroundColor Gray
                & $gitExe push
                if ($LASTEXITCODE -eq 0) {
                    Write-Host "  [OK] Berhasil push ke GitHub." -ForegroundColor Green
                    $pushedAutomatically = $true
                } else {
                    Write-Host "  [PERINGATAN] Git push butuh login/otorisasi." -ForegroundColor Yellow
                }
            }
        }
    } finally {
        Pop-Location
    }
}

if (-not $pushedAutomatically) {
    Write-Host ""
    Write-Host "  [TINDAKAN] Silakan buka GitHub Desktop -> klik 'Commit' & 'Push origin'." -ForegroundColor Yellow
    Read-Host "  Jika sudah selesai Push di GitHub Desktop, tekan Enter untuk lanjut ke VPS"
}

# ------------------------------------------------------------------------------
# STEP 3: Pull, Build & Restart PM2 di VPS
# ------------------------------------------------------------------------------
Write-Step "3/3" "Menjalankan update & build di VPS ($VpsHost)..."
Write-Host "  (Jika diminta password root VPS, ketik password lalu tekan Enter)" -ForegroundColor Yellow
Write-Host ""

$remoteCmd = "cd $VpsDir && PREV=`$(git rev-parse HEAD) && git pull && (git diff --name-only `$PREV HEAD | grep -qx package.json && npm install || true) && npm run build && pm2 restart $Pm2App && pm2 status $Pm2App"

& ssh -t -o ServerAliveInterval=15 -o ServerAliveCountMax=4 $VpsHost $remoteCmd

if ($LASTEXITCODE -ne 0) {
    Write-Host ""
    Write-Host "[ERROR] Update di VPS gagal (exit code: $LASTEXITCODE)." -ForegroundColor Red
    Write-Host "Pastikan koneksi internet & password SSH VPS benar, lalu jalankan ulang." -ForegroundColor Yellow
    exit 1
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
Write-Host "  UPDATE VPS SELESAI & BERHASIL!" -ForegroundColor Green
Write-Host "  Buka browser : $AppUrl" -ForegroundColor White
Write-Host "  Tips         : Tekan Ctrl + Shift + R untuk muat ulang tampilan terbaru." -ForegroundColor Gray
Write-Host "============================================================" -ForegroundColor Green
Write-Host ""
