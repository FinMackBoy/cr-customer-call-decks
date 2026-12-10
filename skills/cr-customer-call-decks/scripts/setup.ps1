# One-time setup on Windows (PowerShell), same as setup.sh: a private Python environment for ccd.py.
# Run: powershell -ExecutionPolicy Bypass -File setup.ps1   Safe to run again; prints the python to use.
$ErrorActionPreference = 'Stop'
$venv = Join-Path $HOME '.cache\cr-customer-call-decks\venv'
$py = Join-Path $venv 'Scripts\python.exe'
if (-not (Test-Path $py)) {
  New-Item -ItemType Directory -Force -Path (Split-Path $venv) | Out-Null
  if (Get-Command py -ErrorAction SilentlyContinue) { & py -3 -m venv $venv }
  elseif (Get-Command python -ErrorAction SilentlyContinue) { & python -m venv $venv }
  else { throw 'No Python 3 found. Install Python 3.9 or newer from python.org and run this again.' }
}
& $py -m pip install --quiet --disable-pip-version-check 'python-pptx>=1.0,<2' 'Pillow>=10' 'lxml>=5' 'pypdf>=4,<6' 'pypdfium2>=4,<6'
if ($LASTEXITCODE -ne 0) { throw 'pip install failed' }
& $py -c "import pptx, PIL, pypdfium2; print('ready:', r'$py')"
