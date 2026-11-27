# Outlook Profile Shortcuts

Pin multiple Outlook (classic) profiles to the Windows 11 taskbar. Each profile gets its own shortcut and its own icon, and clicking one opens Outlook with that profile.

<!-- Video walkthrough: add the YouTube link here after publishing -->

## What you get

- A **Work** and a **Personal** shortcut on your Desktop and in the Start menu, each with the icon you choose
- One click to open a profile, with no "Choose Profile" prompt
- A quick prompt to close Outlook and switch when the other profile is already open

## Requirements

- Windows 11
- Outlook (classic) from Microsoft 365 Apps or Office 2016 and later. The new Outlook is not supported.
- At least two Outlook profiles already set up: **Control Panel > Mail > Show Profiles**
- VBScript available. It is built into Windows 11 today. On version 24H2 and later it is listed under **Settings > System > Optional features**.

## Setup

1. Download **[Outlook-Profile-Shortcuts.zip](../../releases/latest/download/Outlook-Profile-Shortcuts.zip)** and extract it. Keep both files in the same folder.
2. Double-click `Create Outlook Shortcuts.cmd`. Run it as your normal user, not as administrator.
3. Pick the Outlook profile for **Work**, then choose an icon.
4. Pick the Outlook profile for **Personal**, then choose a different icon.
5. Unpin the existing Outlook icon from your taskbar.
6. On the Desktop, right-click each new shortcut, choose **Show more options**, then **Pin to taskbar**.

Windows may show a security warning when you open a downloaded script. Both files are plain text, so you can open them in Notepad and review them first.

If the profile list is empty, click **Manage profiles...** in the picker to open the Mail control panel and add one.

## How switching works

| Outlook is... | Clicking a shortcut... |
| --- | --- |
| closed | opens Outlook with that profile |
| open with the same profile | brings Outlook to the front |
| open with the other profile | asks whether to close Outlook and switch |

Outlook (classic) can only run one profile at a time, and this tool does not change that. It closes Outlook and reopens it with the profile you clicked.

If Outlook has not closed after 45 seconds, for example because it is waiting on an unsaved draft, you are asked whether to force it closed. Forcing it closed loses unsaved drafts.

## Custom names or more than two profiles

The `.cmd` file always creates **Work** and **Personal**. For other names, or a third profile, run the script from PowerShell.

In File Explorer, right-click an empty area of the extracted folder and choose **Open in Terminal**, then run:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
.\New-OutlookProfileShortcuts.ps1 -Labels 'Work','Personal','Client A'
```

The first line only applies to that one PowerShell window.

Running setup again replaces the shortcuts it created before. If you change a profile or an icon, unpin the old taskbar icons and pin the new shortcuts.

## Uninstall

From a terminal in the extracted folder:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
.\New-OutlookProfileShortcuts.ps1 -Uninstall
```

Then unpin any leftover icons from the taskbar.

## What it installs

- `%LOCALAPPDATA%\OutlookProfileShortcuts\` with three files: `Switch-OutlookProfile.ps1`, `Launch.vbs` and `config.json`
- One shortcut per profile on the Desktop and in the Start menu

It needs no administrator rights and makes no network connections. It reads your Outlook profile names from the registry and does not change your profiles or your mail.

## Credits

Made by Ultratec.

- YouTube: [@UltratecJS](https://www.youtube.com/@UltratecJS)
- Website: [ultratecjs.com](https://ultratecjs.com)
