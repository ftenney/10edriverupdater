# Driver Checker

A small, free driver updater for Windows with a Windows 3.11-style window. No ads, no accounts, no fees.

![Driver Checker](screenshot.png)

## What it does

1. Lists every driver on your PC: version, date, and status.
2. Asks Windows Update which newer drivers exist for your exact hardware, and matches each one to your devices by hardware ID.
3. Flags devices that have errors or no driver.
4. Makes a restore point, then downloads and installs the updates you check.
5. Opens the official NVIDIA, AMD, or Intel page for your graphics card. Those makers release drivers faster than Windows Update.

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
