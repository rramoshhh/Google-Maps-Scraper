#!/usr/bin/env bash
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"

echo "[setup] Installing Ubuntu packages for Python and Google Chrome"
sudo apt-get update
sudo apt-get install -y \
  ca-certificates \
  curl \
  gnupg \
  python3 \
  python3-pip \
  python3-venv \
  unzip

if [[ ! -f /usr/share/keyrings/google-chrome.gpg ]]; then
  curl -fsSL https://dl.google.com/linux/linux_signing_key.pub \
    | sudo gpg --dearmor -o /usr/share/keyrings/google-chrome.gpg
fi

echo "deb [arch=amd64 signed-by=/usr/share/keyrings/google-chrome.gpg] http://dl.google.com/linux/chrome/deb/ stable main" \
  | sudo tee /etc/apt/sources.list.d/google-chrome.list >/dev/null

echo "[setup] Installing Google Chrome stable and required shared libraries"
sudo apt-get update
sudo apt-get install -y \
  google-chrome-stable \
  fonts-liberation \
  libasound2t64 \
  libatk-bridge2.0-0 \
  libatk1.0-0 \
  libcups2 \
  libdbus-1-3 \
  libdrm2 \
  libgbm1 \
  libgtk-3-0 \
  libnspr4 \
  libnss3 \
  libu2f-udev \
  libvulkan1 \
  libx11-6 \
  libx11-xcb1 \
  libxcb1 \
  libxcomposite1 \
  libxdamage1 \
  libxext6 \
  libxfixes3 \
  libxkbcommon0 \
  libxrandr2 \
  xdg-utils

echo "[setup] Creating virtual environment"
python3 -m venv "${REPO_ROOT}/.venv"

echo "[setup] Installing Python dependencies"
source "${REPO_ROOT}/.venv/bin/activate"
python -m pip install --upgrade pip
python -m pip install -r "${REPO_ROOT}/requirements.txt"

echo "[setup] Verifying Chrome availability"
if command -v google-chrome >/dev/null 2>&1; then
  google-chrome --version
else
  google-chrome-stable --version
fi

cat <<'EOF'

[setup] Complete.

Next steps:
  source .venv/bin/activate
  python -m unittest tests.test_discovery -q
  python main.py --query "restaurants in Milan" --max-results 25 --discovery-target 50

Notes:
  - Selenium Manager resolves ChromeDriver automatically.
  - WSLg or another X server is required to display Chrome from WSL.
EOF
