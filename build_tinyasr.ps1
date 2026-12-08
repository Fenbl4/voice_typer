# Сборка движка распознавания Телеграма (tinyasr) в tinyasr.dll рядом с voice_typer.py.
# Та же библиотека, которую собирает Telegram Desktop (его Telegram/build/prepare/prepare.py берёт
# github.com/dkaraush/tinyasr). Нужен Rust (rustup, toolchain stable-x86_64-pc-windows-msvc).
# Ревизия закреплена: файлы моделей в voice_typer.py сверены с ней по SHA-256.
param(
    [string]$Revision = "4171b3adb0b5fbeb99864435910d21cc40057652"
)
$ErrorActionPreference = "Stop"

$here = $PSScriptRoot
$src = Join-Path $here "build\tinyasr-src"
$cargo = Join-Path $env:USERPROFILE ".cargo\bin\cargo.exe"
if (-not (Test-Path $cargo)) { $cargo = "cargo" }

if (-not (Test-Path (Join-Path $src ".git"))) {
    New-Item -ItemType Directory -Force $src | Out-Null
    git -C $src init -q
    git -C $src remote add origin https://github.com/dkaraush/tinyasr.git
    # Модели (~560 МБ) из репозитория не нужны: только исходники и заголовок.
    git -C $src sparse-checkout set --cone include src
}
git -C $src fetch -q --depth=1 --filter=blob:none origin $Revision
if ($LASTEXITCODE -ne 0) { throw "git fetch $Revision failed" }
git -C $src checkout -q FETCH_HEAD
if ($LASTEXITCODE -ne 0) { throw "git checkout $Revision failed" }

Push-Location $src
try {
    & $cargo rustc --release --features c-api --lib --crate-type cdylib
    if ($LASTEXITCODE -ne 0) { throw "cargo build failed" }
} finally {
    Pop-Location
}

$dll = Join-Path $src "target\release\tinyasr.dll"
Copy-Item $dll (Join-Path $here "tinyasr.dll") -Force
$hash = (Get-FileHash (Join-Path $here "tinyasr.dll") -Algorithm SHA256).Hash
Write-Host "tinyasr.dll ($Revision) SHA-256 $hash"
