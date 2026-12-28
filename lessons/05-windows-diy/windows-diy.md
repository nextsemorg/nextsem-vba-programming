# Windows DIY — Daily Productivity Shortcuts & Tips

## 1. Create 1-Word Global Shortcuts (`Win + R`, CMD, PowerShell)
Windows automatically includes `C:\Users\<YourName>\AppData\Local\Microsoft\WindowsApps\` in your User `PATH`.
Any `.cmd` file placed there becomes a global 1-word command!

### Example A: Open a project folder in VS Code (`vba.cmd`)
Create `C:\Users\Manoj\AppData\Local\Microsoft\WindowsApps\vba.cmd`:
```bat
@code "c:\Users\Manoj\nextsemorg\nextsem-vba-programming"
```
Now type `vba` in **Win + R**, **CMD**, or **PowerShell** to launch VS Code straight into that project.

### Example B: Open Desktop in File Explorer (`desktop.cmd`)
Works whether OneDrive Desktop backup is ON or OFF:
```bat
@powershell -NoProfile -Command "Start-Process ([Environment]::GetFolderPath('Desktop'))"
```

---

## 2. PowerShell Startup Profile (`$PROFILE`)
PowerShell runs `$PROFILE` automatically every time you open a terminal. Add custom functions like:
```powershell
function vba { code 'c:\Users\Manoj\nextsemorg\nextsem-vba-programming' }
```

---

## 3. Remember Window Size & Position Automatically
- **Built-in Rule:** Always unmaximize (Restore) a window, resize/position it, and close it gracefully via `X` (never force-kill with `Stop-Process -Force` or Task Manager) so the app saves its coordinates.
- **Windows 11 Setting:** `Settings → System → Display → Multiple displays → Remember window locations based on monitor connection`.
- **Pro Tool (Microsoft PowerToys):**
  ```powershell
  winget install Microsoft.PowerToys
  ```
  Use **FancyZones** (`Shift + Drag` to snap into exact custom layouts) and **Workspaces** (1-click launch all apps in saved positions).
