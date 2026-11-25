# Starts Jarvis: Claude Code in this folder, with its own isolated config and the Telegram channel on.
# Usage:  powershell -ExecutionPolicy Bypass -File %USERPROFILE%\Jarvis\start-jarvis.ps1 [extra claude args...]

# ponytail: reload PATH so a freshly installed Bun is found without restarting Windows.
$env:Path = [Environment]::GetEnvironmentVariable("Path", "User") + ";" + [Environment]::GetEnvironmentVariable("Path", "Machine")

# Jarvis must run on the Claude subscription, never pay-per-use API billing:
# hide any API key from this process only (other projects keep theirs).
Remove-Item Env:ANTHROPIC_API_KEY -ErrorAction SilentlyContinue

# Own config folder: only the Telegram plugin, Jarvis's own settings, no global hooks/CLAUDE.md/80 connectors.
# Telegram token + allowlist live in .claude-config\channels\telegram (never commit this folder).
$env:CLAUDE_CONFIG_DIR = Join-Path $PSScriptRoot ".claude-config"

Set-Location $PSScriptRoot
$Host.UI.RawUI.WindowTitle = "Jarvis"

# Read-only dashboard at http://localhost:8765 (exits on its own if one is already running).
Start-Process py -ArgumentList "`"$PSScriptRoot\tools\dashboard.py`"" -WindowStyle Hidden

# START-DAY = first message: Jarvis sets today's 07/12/13/18 jobs (see CLAUDE.md "Daily schedule").
# Normally started by restart-jarvis.ps1 (Task Scheduler: at login + daily 04:00).
# The prompt goes first: --channels takes several values and would swallow anything after it.
claude "START-DAY" @args --channels plugin:telegram@claude-plugins-official
