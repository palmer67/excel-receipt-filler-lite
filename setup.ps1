$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $MyInvocation.MyCommand.Path
$python = Join-Path $project '.venv\Scripts\python.exe'
if (-not (Test-Path -LiteralPath $python)) {
    throw 'Create a project-local Python 3.12 venv before setup; do not modify other project runtimes.'
}
@'
[global]
index-url = https://pypi.tuna.tsinghua.edu.cn/simple
disable-pip-version-check = true
'@ | Set-Content -LiteralPath (Join-Path $project '.venv\pip.ini') -Encoding utf8
& $python -m pip install --index-url https://pypi.tuna.tsinghua.edu.cn/simple -r (Join-Path $project 'requirements-lock.txt')
if ($LASTEXITCODE -ne 0) { throw 'Dependency installation failed; no external mirror fallback.' }
& $python (Join-Path $project 'tools\prepare_models.py')
if ($LASTEXITCODE -ne 0) { throw 'Local model preparation failed.' }
