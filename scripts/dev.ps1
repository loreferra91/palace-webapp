$ErrorActionPreference = 'Stop'

$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$frontend = Join-Path $root 'frontend'
$venvPython = Join-Path $root '.venv-win\Scripts\python.exe'
$backendPort = 8000
$frontendPort = 5173
$backend = $null
$frontendServer = $null
$backup = $null
$exitCode = 0

function Assert-FreePort([int]$port) {
    $listener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, $port)
    try {
        $listener.Start()
    } catch {
        throw "La porta $port e' gia' occupata. Chiudi la precedente istanza di Palace e riprova."
    } finally {
        $listener.Stop()
    }
}

function Wait-ForUrl([string]$label, [string]$url, $process) {
    for ($attempt = 0; $attempt -lt 80; $attempt++) {
        $process.Refresh()
        if ($process.HasExited) { throw "$label si e' arrestato durante l'avvio." }
        try {
            $response = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 1
            if ($response.StatusCode -eq 200) { return }
        } catch { }
        Start-Sleep -Milliseconds 250
    }
    throw "$label non risponde su $url."
}

try {
    Set-Location $root
    Write-Host '======================================'
    Write-Host '        Palace Webapp locale'
    Write-Host '======================================'
    Write-Host "Cartella: $root"
    Write-Host "Backend API: http://127.0.0.1:$backendPort"
    Write-Host "Frontend:    http://127.0.0.1:$frontendPort"
    Write-Host ''

    Assert-FreePort $backendPort
    Assert-FreePort $frontendPort

    if (-not (Test-Path (Join-Path $root 'backend\palace.sqlite3')) -and
        -not $env:PALACE_ADMIN_PASSWORD) {
        $securePassword = Read-Host 'Password iniziale amministratore' -AsSecureString
        $pointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($securePassword)
        try {
            $env:PALACE_ADMIN_PASSWORD = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($pointer)
        } finally {
            [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($pointer)
        }
        if ($env:PALACE_ADMIN_PASSWORD.Length -lt 8) {
            throw 'La password iniziale deve contenere almeno 8 caratteri.'
        }
    }

    if (-not (Test-Path $venvPython)) {
        Write-Host 'Creo ambiente Python .venv-win...'
        if (Get-Command py.exe -ErrorAction SilentlyContinue) {
            & py.exe -3 -m venv (Join-Path $root '.venv-win')
        } elseif (Get-Command python.exe -ErrorAction SilentlyContinue) {
            & python.exe -m venv (Join-Path $root '.venv-win')
        } else {
            throw 'Python 3 non trovato. Installa Python 3 e riprova.'
        }
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path $venvPython)) {
            throw 'Creazione ambiente Python non riuscita.'
        }
    }

    if (-not (Get-Command node.exe -ErrorAction SilentlyContinue)) {
        foreach ($candidate in @("$env:ProgramFiles\nodejs", "${env:ProgramFiles(x86)}\nodejs")) {
            if (Test-Path (Join-Path $candidate 'node.exe')) {
                $env:PATH = "$candidate;$env:PATH"
                break
            }
        }
    }
    if (-not (Get-Command node.exe -ErrorAction SilentlyContinue)) {
        throw 'Node.js non trovato. Installa Node.js e riprova.'
    }

    $requirements = Join-Path $root 'requirements.txt'
    $stamp = Join-Path $root '.venv-win\.requirements.sha256'
    $requiredHash = (Get-FileHash $requirements -Algorithm SHA256).Hash + (Get-FileHash (Join-Path $root 'constraints.txt') -Algorithm SHA256).Hash
    & $venvPython -m pip check *> $null
    $dependencyCheck = $LASTEXITCODE
    if (-not (Test-Path $stamp) -or (Get-Content $stamp -Raw).Trim() -ne $requiredHash -or $dependencyCheck -ne 0) {
        Write-Host 'Installo dipendenze Python aggiornate...'
        & $venvPython -m pip install -r $requirements
        if ($LASTEXITCODE -ne 0) { throw 'Installazione dipendenze Python non riuscita.' }
        Set-Content -Path $stamp -Value $requiredHash -NoNewline
    }

    Write-Host 'Avvio backend e frontend...'
    $backend = Start-Process -FilePath $venvPython -ArgumentList '-m uvicorn backend.main:app --host 127.0.0.1 --port 8000' -WorkingDirectory $root -NoNewWindow -PassThru
    Remove-Item Env:PALACE_ADMIN_PASSWORD -ErrorAction SilentlyContinue
    $frontendServer = Start-Process -FilePath $venvPython -ArgumentList '-m http.server 5173 --bind 127.0.0.1' -WorkingDirectory $frontend -NoNewWindow -PassThru
    Wait-ForUrl 'Backend API' "http://127.0.0.1:$backendPort/docs" $backend
    Wait-ForUrl 'Frontend' "http://127.0.0.1:$frontendPort/" $frontendServer
    $backup = Start-Process -FilePath $venvPython -ArgumentList 'scripts/backup_sqlite.py --watch' -WorkingDirectory $root -NoNewWindow -PassThru

    Start-Process "http://127.0.0.1:$frontendPort/"
    Write-Host ''
    Write-Host "Palace pronto: http://127.0.0.1:$frontendPort/"
    Write-Host 'Premi CTRL+C in questa finestra per fermarlo.'
    while ($true) {
        Start-Sleep -Seconds 1
        $backend.Refresh()
        $frontendServer.Refresh()
        if ($backend.HasExited -or $frontendServer.HasExited) {
            throw 'Un servizio Palace si e' arrestato.'
        }
    }
} catch {
    $exitCode = 1
    Write-Host "Errore: $($_.Exception.Message)" -ForegroundColor Red
} finally {
    if ($backend -and -not $backend.HasExited) { Stop-Process -Id $backend.Id -Force -ErrorAction SilentlyContinue }
    if ($frontendServer -and -not $frontendServer.HasExited) { Stop-Process -Id $frontendServer.Id -Force -ErrorAction SilentlyContinue }
    if ($backup -and -not $backup.HasExited) { Stop-Process -Id $backup.Id -Force -ErrorAction SilentlyContinue }
    Remove-Item Env:PALACE_ADMIN_PASSWORD -ErrorAction SilentlyContinue
}
exit $exitCode
