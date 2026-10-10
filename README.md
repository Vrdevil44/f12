# f12 — Remote EPDR Uninstaller + Time Tracker

IT admin tooling: scripts for remote endpoint management and time tracking.

## What's here

- `app/TimeTracker.ps1` — WPF floating time tracker (start/end day, project dropdown, daily reports)
- `GU_AGENT.exe`, `GU_PROT.exe` — *removed from git history* (binaries don't belong in source control); these were generic uninstallers for remotely removing WatchGuard Panda Security EPDR tooling. Rebuild from source if needed.

## Why the .exes were removed

Compiled binaries in git bloat the repo and can't be reviewed. The PowerShell source is the real artifact — it documents the actual technique.

## Run the time tracker

```powershell
.\app\TimeTracker.ps1
```

Requires PowerShell 5.1+.
