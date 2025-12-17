# Windows Setup Script for Timesheet Automation
# Run this script in PowerShell (as Administrator if needed)

# Create virtual environment
python -m venv .venv

# Activate virtual environment
.venv\Scripts\Activate.ps1

# Upgrade pip
python -m pip install --upgrade pip

# Install dependencies
pip install -r requirements.txt

Write-Host "Setup complete. You can now run python desktop_app.py or build the .exe as per INSTALLATION.md."
