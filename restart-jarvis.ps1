# Restarts Jarvis in a fresh window with a fresh context.
# Run by Task Scheduler: "Jarvis - restart" (daily 04:00) and "Jarvis - start at login".
# Only one session may poll the Telegram bot, so every old Jarvis process is closed first.
$old = Get-CimInstance Win32_Process | Where-Object {
    $_.ProcessId -ne $PID -and $_.CommandLine -and (
        $_.CommandLine -match '--channels plugin:telegram' -or                   # Jarvis's claude.exe
        $_.CommandLine -match 'Jarvis[\\/]\.claude-config[\\/]plugins.*telegram' -or  # its Telegram server (bun)
        $_.CommandLine -match '[\\/ ]start-jarvis\.ps1')                         # the window running the launcher
}
$old | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
if ($old) { Start-Sleep -Seconds 5 }  # let Telegram release the old poller
Start-Process powershell -ArgumentList '-NoExit', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSScriptRoot\start-jarvis.ps1`""
