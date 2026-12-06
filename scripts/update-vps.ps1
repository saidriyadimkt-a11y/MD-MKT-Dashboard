# ==============================================================================
# AUTO DEPLOY SCRIPT: Local Workspace -> GitHub Desktop -> VPS Production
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

function Open-GitHubDesktop {
    $candidates = @(
        (Join-Path $env:LOCALAPPDATA 'GitHubDesktop\GitHubDesktop.exe')
    )
    $ghDesktopRoot = Join-Path $env:LOCALAPPDATA 'GitHubDesktop'
    if (Test-Path $ghDesktopRoot) {
        $appExe = Get-ChildItem -Path $ghDesktopRoot -Directory -Filter 'app-*' -ErrorAction SilentlyContinue |
            Sort-Object Name -Descending |
            ForEach-Object { Join-Path $_.FullName 'GitHubDesktop.exe' } |
            Where-Object { Test-Path $_ } |
            Select-Object -First 1
        if ($appExe) { $candidates += $appExe }
    }

    foreach ($exe in $candidates) {
        if ($exe -and (Test-Path $exe)) {
            Start-Process -FilePath $exe
            return $true
        }
    }
    return $false
}

Write-Host ""
Write-Host "  MD & MKT DASHBOARD - AUTO UPDATE KE VPS" -ForegroundColor Yellow
Write-Host "  Sumber : $SourceDir" -ForegroundColor Gray
Write-Host "  Repo   : $RepoDir" -ForegroundColor Gray
Write-Host "  VPS    : $VpsHost ($VpsDir)" -ForegroundColor Gray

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
# STEP 2: Commit Lokal & Push via GitHub Desktop (tanpa login browser!)
# ------------------------------------------------------------------------------
Write-Step "2/3" "Commit & Push ke GitHub lewat GitHub Desktop..."

$gitExe = Find-GitExe
$needsDesktopPush = $true

if ($gitExe) {
    Push-Location $RepoDir
    try {
        $status = & $gitExe status --porcelain
        if (-not [string]::IsNullOrWhiteSpace(($status -join ''))) {
            $defaultMsg = "Update dashboard $(Get-Date -Format 'yyyy-MM-dd HH:mm')"
            Write-Host "  -> Menyiapkan commit lokal: $defaultMsg" -ForegroundColor Gray
            & $gitExe -c core.safecrlf=false add -A 2>$null
            & $gitExe -c core.safecrlf=false commit -m $defaultMsg
            if ($LASTEXITCODE -eq 0) {
                Write-Host "  [OK] Commit lokal berhasil dibuat." -ForegroundColor Green
            }
        } else {
            Write-Host "  [INFO] Tidak ada file baru yang belum di-commit." -ForegroundColor Gray
        }

        # Cek apakah ada commit yang belum di-push ke origin (misalnya commit sebelumnya)
        $aheadRaw = & $gitExe rev-list --count "@{u}..HEAD" 2>$null
        $aheadCount = 0
        if ($LASTEXITCODE -eq 0 -and [int]::TryParse(($aheadRaw -join '').Trim(), [ref]$aheadCount)) {
            if ($aheadCount -gt 0) {
                Write-Host "  [INFO] Ada $aheadCount commit siap di-push ke GitHub." -ForegroundColor Yellow
                $needsDesktopPush = $true
            } else {
                Write-Host "  [OK] Semua commit sudah sinkron dengan GitHub. Langsung lanjut ke VPS..." -ForegroundColor Green
                $needsDesktopPush = $false
            }
        }
    } finally {
        Pop-Location
    }
}

if ($needsDesktopPush) {
    $opened = Open-GitHubDesktop
    Write-Host ""
    if ($opened) {
        Write-Host "  [TINDAKAN] GitHub Desktop sudah dibuka otomatis." -ForegroundColor Yellow
    } else {
        Write-Host "  [TINDAKAN] Silakan buka aplikasi GitHub Desktop." -ForegroundColor Yellow
    }
    Write-Host "  -> Pilih repo 'MD-MKT-Dashboard', lalu klik tombol biru 'Push origin'." -ForegroundColor White
    Write-Host ""
    Read-Host "  Jika tombol 'Push origin' sudah selesai, tekan ENTER di sini untuk lanjut update VPS"
}

# ------------------------------------------------------------------------------
# STEP 3: Pull, Build & Restart PM2 di VPS (dukung SSH Key otomatis)
# ------------------------------------------------------------------------------
Write-Step "3/3" "Menjalankan update & build di VPS ($VpsHost)..."

$localCfgDir = Join-Path $env:LOCALAPPDATA 'MD-MKT-Dashboard'
$savedKeyFile = Join-Path $localCfgDir 'vps-key-path.txt'

function Find-CandidateSshKeys {
    $found = @()
    $searchDirs = @(
        (Join-Path $env:USERPROFILE '.ssh'),
        'D:\APLIKASI',
        $SourceDir,
        (Join-Path $env:USERPROFILE 'Desktop'),
        (Join-Path $env:USERPROFILE 'Downloads')
    )
    foreach ($dir in $searchDirs) {
        if (-not (Test-Path $dir)) { continue }
        $items = Get-ChildItem -Path $dir -File -ErrorAction SilentlyContinue | Where-Object {
            ($_.Extension -in '.pem', '.key', '.ppk') -or
            ($_.Name -match '^id_(ed25519|rsa|ecdsa)$')
        }
        foreach ($it in $items) {
            if ($it.Extension -ne '.ppk') {
                $found += $it.FullName
            }
        }
    }
    return ($found | Select-Object -Unique)
}

$sshKeyPath = ''
if (Test-Path $savedKeyFile) {
    $candidate = (Get-Content -Path $savedKeyFile -Raw -ErrorAction SilentlyContinue)
    if ($candidate) {
        $candidate = $candidate.Trim().Trim('"')
        if (Test-Path $candidate) { $sshKeyPath = $candidate }
    }
}

if (-not $sshKeyPath) {
    $candidates = @(Find-CandidateSshKeys)
    if ($candidates.Count -eq 1) {
        $sshKeyPath = $candidates[0]
        Write-Host "  -> SSH Key terdeteksi otomatis: $sshKeyPath" -ForegroundColor Gray
    } elseif ($candidates.Count -gt 1) {
        Write-Host "  Ditemukan beberapa file SSH Key di komputer Anda:" -ForegroundColor Yellow
        for ($i = 0; $i -lt $candidates.Count; $i++) {
            Write-Host "    [$($i + 1)] $($candidates[$i])" -ForegroundColor White
        }
        $pick = Read-Host "  Pilih nomor key untuk VPS (atau tekan Enter untuk ketik/drag path lain)"
        $idx = 0
        if ([int]::TryParse($pick, [ref]$idx) -and $idx -ge 1 -and $idx -le $candidates.Count) {
            $sshKeyPath = $candidates[$idx - 1]
        }
    }
}

$remoteCmd = "export PATH=/usr/local/sbin:/usr/local/bin:/usr/sbin:/usr/bin:/sbin:/bin:`$PATH && (test -s /root/.nvm/nvm.sh && . /root/.nvm/nvm.sh || true) && cd $VpsDir && git log -1 --oneline && PREV=`$(git rev-parse HEAD) && git pull origin main && git log -1 --oneline && (git diff --name-only `$PREV HEAD | grep -qx package.json && npm install || true) && npm run build && ls -lh dist/index.html && pm2 restart $Pm2App && pm2 status $Pm2App"

function Invoke-VpsSsh($keyPath) {
    $sshArgs = @('-t', '-o', 'ServerAliveInterval=15', '-o', 'ServerAliveCountMax=4')
    if ($keyPath -and (Test-Path $keyPath)) {
        $sshArgs += @('-i', $keyPath)
    }
    $sshArgs += @($VpsHost, $remoteCmd)
    & ssh @sshArgs
    return $LASTEXITCODE
}

$sshExit = Invoke-VpsSsh $sshKeyPath

if ($sshExit -ne 0) {
    Write-Host ""
    Write-Host "  [INFO] Koneksi SSH ditolak (VPS membutuhkan file SSH Private Key, misal .pem / id_rsa / id_ed25519)." -ForegroundColor Yellow
    Write-Host "  Silakan DRAG & DROP file SSH Key VPS Anda ke jendela ini (atau paste lokasinya), lalu tekan ENTER." -ForegroundColor White
    $inputKey = Read-Host "  Path file SSH Key (kosongkan untuk batal)"
    $inputKey = if ($inputKey) { $inputKey.Trim().Trim('"').Trim("'") } else { '' }
    if ($inputKey -and (Test-Path $inputKey)) {
        if (-not (Test-Path $localCfgDir)) { New-Item -ItemType Directory -Path $localCfgDir -Force | Out-Null }
        Set-Content -Path $savedKeyFile -Value $inputKey -Encoding UTF8
        Write-Host "  [OK] Lokasi SSH Key disimpan lokal untuk pemakaian berikutnya." -ForegroundColor Green
        $sshExit = Invoke-VpsSsh $inputKey
    }
}

if ($sshExit -eq 0 -and $sshKeyPath) {
    if (-not (Test-Path $localCfgDir)) { New-Item -ItemType Directory -Path $localCfgDir -Force | Out-Null }
    Set-Content -Path $savedKeyFile -Value $sshKeyPath -Encoding UTF8
}

if ($sshExit -ne 0) {
    Write-Host ""
    Write-Host "[ERROR] Update di VPS gagal (exit code: $sshExit)." -ForegroundColor Red
    Write-Host "Jika Anda biasanya login VPS pakai file key (.pem/.key) atau port khusus, silakan beri tahu format perintah ssh Anda." -ForegroundColor Yellow
    exit 1
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
Write-Host "  UPDATE VPS SELESAI & BERHASIL!" -ForegroundColor Green
Write-Host "  Buka browser : $AppUrl" -ForegroundColor White
Write-Host "  Tips         : Tekan Ctrl + Shift + R untuk muat ulang tampilan terbaru." -ForegroundColor Gray
Write-Host "============================================================" -ForegroundColor Green
Write-Host ""
