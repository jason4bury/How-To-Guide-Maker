<p align="center">
  <img src="assets/How-To-Guide-Maker.png" alt="How-To Guide Maker icon" width="128">
</p>

# How-To Guide Maker

Make big-print, step-by-step how-to guides with pictures, ready to print or save as Word.

![Version](https://img.shields.io/badge/version-v1.02-blue) ![Platform](https://img.shields.io/badge/platform-Windows-0078D6) ![PowerShell](https://img.shields.io/badge/PowerShell-5.1-5391FE) ![Licence](https://img.shields.io/badge/licence-MIT-green) ![Last commit](https://img.shields.io/github/last-commit/jason4bury/How-To-Guide-Maker)

## ✨ Features

How-To Guide Maker is a PowerShell/WPF tool for making clear, big-print guides for someone who needs the steps written down: how to use the TV remote, how to make a video call, how to set the heating. You type the steps, add pictures, and see the guide as it will print while you go.

- **Guides made of how-tos**: each guide has a front (title, a line under it, a few words to start and notes for the end) and any number of how-tos, each a heading and its steps. Move how-tos and steps up and down, or take them away.
- **Four kinds of step**: numbered steps (the number in a coloured box), plain text, note boxes (tinted, for something to remember) and small tables (type a row a line with `|` between the boxes).
- **Pictures**: from a file, pasted from the clipboard (Windows+Shift+S, then Paste picture or Ctrl+V), or dragged onto a step; small, medium or large on the page. Big photos are made smaller so guides stay quick.
- **Little pictures in the words**: keep pictures of buttons with a name, then type the name in square brackets, such as `Press the [Play] button`, and the picture sits in the line. Renaming a little picture changes it in every step.
- **Big, clear print**: Large, Extra large or Huge text, a choice of easy-to-read fonts, A4 or Letter paper, each how-to on a new page if you like, and a list of the how-tos at the start.
- **See it as it will print**: the preview beside the steps changes as you type and jumps to the how-to you're working on. Everything is saved as you go.
- **Print, Word, PDF or web page**: printed pages have the guide's title and page number at the foot. Word documents are made without Word being needed; the web page is one file with the pictures inside it, to email or open in any browser.
- **Read a Word guide**: bring in a guide you already typed in Word (.docx, or .doc when Word is installed). Headings start how-tos, numbered lists and tables come in, and pictures come too. The Word file is only read, never changed.
- **Cancel**: started a guide or added a how-to and changed your mind? One button takes it away and goes back to where you were.
- **Find, copy and remove**: the Find box (with Clear) looks through every guide's words; copy a guide to start a similar one; removed guides go to the Recycle Bin.
- **Backups**: every guide and its pictures in one zip, and Restore puts one back (keeping a copy of what you had).
- **Light, dark or the same as Windows**, slim scroll bars, Help (F1) and About.

## 🖼️ Screenshots

![How-To Guide Maker main window](docs/screenshots/main-window.png)

## 📋 Requirements

- Windows 10 or 11.
- Windows PowerShell 5.1 (built into Windows) with .NET Framework 4.7.2 or later.
- Microsoft Word only to read old `.doc` files; `.docx` files are read and made without it.

## 📦 Installation

1. Download `How-To-Guide-Maker-v1.02.zip` from the [latest release](../../releases/latest) and unzip it wherever you like to keep it.
2. Double-click **How-To Guide Maker.cmd** in the unzipped folder. It makes a **How-To Guide Maker** shortcut there and in the Start menu, and starts the tool. From then on, use the shortcut, the Start menu or a pinned taskbar button.

Nothing is installed and no Windows settings are changed. The shortcut runs the script with PowerShell's execution policy bypassed for that run only.

**From the repo:** clone it and double-click **Start How-To Guide Maker.cmd**.

### Why no exe

Home tools used to ship as PS2EXE exes, and antivirus programs (ESET among them) kept flagging those exes as generic trojans by mistake. A plain script and a shortcut give the same one-click start without the false alarms, and you can read exactly what runs.

### Build a release

Double-click **Build.cmd** in the repo folder. It reads `build.json`, checks every script for syntax errors and that `$script:AppVersion` matches the newest `CHANGELOG.md` entry, runs PSScriptAnalyzer if it's installed, copies the release files into `..\Builds\How-To Guide Maker v<version>\`, zips that folder for the GitHub release, refreshes `..\Builds\How-To Guide Maker.lnk` (what the Home Launcher starts) and scans the result with ESET's command-line scanner if it's installed.

`tools\Make-Icon.ps1` draws the icon (`assets\How-To-Guide-Maker.ico` and `.png`).

## 🚀 Usage

1. Start How-To Guide Maker (the shortcut, the Start menu, or **How-To Guide Maker.cmd**).
2. Press **New guide** (Ctrl+N). On the **Front** page give it a title, such as *Using the TV*, and pick the text size.
3. Press **Add a how-to**, type its heading, such as *How to watch a recorded programme*, then **Add a step** for each step. Add a picture to any step.
4. For buttons in the words, open **Little pictures...**, add a picture of each button with a name, then type `[Name]` in a step.
5. Check the preview on the right, then **Print...** (Ctrl+P) or **Save as...** a Word document, PDF or web page.

Already have guides in Word? **Read a Word guide...** brings one in as a new guide to tidy up.

## ⚙️ Configuration

**Where guides live:** everything How-To Guide Maker stores is in `%APPDATA%\How-To Guide Maker\`. It stays on your PC and is never inside the repo or the `Builds\` folder, so rebuilding or updating can't touch it. Nothing is sent anywhere.

- `Guides\`: a folder for each guide, with `guide.json` (its words) and `pictures\`.
- `settings.json`: the look and where the window was.
- `Backups\`: what you had before a backup was put back.
- `How-To Guide Maker.log`: anything that went wrong.

**Settings** has the look (Light, Dark or the same as Windows) and opens the guides folder.

## 📝 Changelog

See [CHANGELOG.md](CHANGELOG.md).

## 📄 Licence

[MIT](LICENSE). Copyright (c) 2026 Jason Rhodes.

Created by Jason Rhodes, built with Claude (Anthropic).
