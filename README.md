# Driver Checker

A small, free driver updater for Windows with a Windows 3.11-style window. No ads, no accounts, no fees.

![Driver Checker](screenshot.png)

## What it does

1. Lists every driver on your PC: version, date, and status.
2. Asks Windows Update which newer drivers exist for your exact hardware, and matches each one to your devices by hardware ID.
3. Flags devices that have errors or no driver.
4. Makes a restore point, then downloads and installs the updates you check.
5. Checks your graphics card with its maker, since NVIDIA, AMD, and Intel release drivers faster than Windows Update. Cards with a newer driver show **Maker update**. **Install Graphics Driver** then installs NVIDIA drivers for you, or opens the AMD or Intel download page.
6. Right-click any device to install just its update, reinstall a broken device, open it in Device Manager, or copy its hardware ID.

## How the NVIDIA install works

1. Makes a restore point (if that option is on).
2. Downloads the driver NVIDIA lists for your exact card, from NVIDIA's own download server only.
3. Checks the file's digital signature. If NVIDIA Corporation didn't sign it, the app deletes it and stops.
4. Runs NVIDIA's installer silently (`-s -noreboot`). Your NVIDIA settings stay as they are.
5. Reads the driver version again to confirm the install, deletes the installer, and offers to restart.

7. **Startup Programs** shows everything that starts with Windows and helps you turn off what you don't need. See below.

## Startup Programs

![Startup Programs](screenshot-startup.png)

Background programs can use your network during games and cause lag or packet loss. Click **Startup Programs** to see everything that starts with Windows, from four places:

| Where | Task Manager shows it? |
|---|---|
| Registry "Run" entries | Yes |
| Startup folders | Yes |
| Scheduled tasks that run at sign-in, at startup or every hour | **No** |
| Background services from companies other than Microsoft | **No** |

For each item it shows who made it, when it runs, whether it's running now, and whether it's **using the internet right now**. Each item gets a suggestion:

- **Keep:** security software, anti-cheat, sound, touchpad, special keys, graphics control panel
- **Safe to turn off:** updaters, game launchers, chat and music apps, Adobe helpers, HP tracking, leftovers whose program is gone
- **Your choice:** cloud sync, RGB and macro software, graphics overlays, VPNs, printer helpers, anything unknown

**Turn Off All Suggested** handles the safe ones in one click, then offers to close the ones running now. Everything can be turned back on:

- Sign-in apps are switched off the same way Task Manager does it.
- Scheduled tasks are disabled, not deleted.
- Services are set to start only when needed. The app remembers how each one was set, in `%APPDATA%\DriverChecker\startup_changes.json`, and restores it when you turn it back on.

Right-click an item to turn it on or off, close it now, open its file location, or search online for what it is.

## Where graphics driver info comes from

| Maker | Source |
|---|---|
| NVIDIA | NVIDIA's driver search service, for your exact card |
| AMD | The newest Adrenalin version listed on AMD's driver page |
| Intel | The newest version listed on Intel's Arc and Iris Xe driver page |

If a maker's site doesn't answer, the app says so and offers to open the page so you can check by hand.

## Run it

You need Python 3.8 or newer from [python.org](https://www.python.org/downloads/). Tkinter comes with it.

Double-click `driver_checker.pyw`, or run:

```bat
pythonw driver_checker.pyw
```

To try the window with fake data (works on any computer):

```bat
python driver_checker.pyw --demo
```

Installing drivers needs admin rights. The app offers to restart itself as administrator when you click **Install Checked**.

## Make a single .exe (optional)

```bat
pip install pyinstaller
```

```bat
pyinstaller --onefile --windowed --uac-admin --name "Driver Checker" driver_checker.pyw
```

The program lands in `dist\Driver Checker.exe`. `--uac-admin` makes it ask for admin rights on launch, so you skip the restart step.

## Options

- **Options > Create a restore point before installing** (on by default)
- **Options > Install updates automatically after each scan** (off by default)

## Undo an update

Search the Start menu for **Create a restore point**, click **System Restore**, and pick **Before Driver Checker updates**.
