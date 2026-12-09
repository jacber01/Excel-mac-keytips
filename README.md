# Excel Mac KeyTips (Hammerspoon)

> Update: there is now a native macOS app version: [ExcelKeyTips](https://github.com/ClankerFarm/ExcelKeyTips). No Hammerspoon needed, just download the DMG, drag it to Applications, and it updates itself with one click. It is extremely vibecoded though, I simply posted my old script into claude and asked it to make a native mac app out of it. For this reason, my script will stay here for reference (in case anyone else wish to replicate this). 

This project brings Windows-style **KeyTips** to Microsoft Excel on macOS using [Hammerspoon](https://www.hammerspoon.org/).  
It overlays clean visual labels for the **Borders**, **Format**, **Freeze**, **Insert** and **Delete** dropdown menus and allows activating options directly from the keyboard.

## Features
- Custom visual KeyTips for Excel menus (`Borders`, `Format`, `Freeze`,`Insert`, `Delete` & `More...`).
- Matches native KeyTips appearance (dark gray pill, white text).
- Automatically appears when menus are opened through the native keytips (`Option→H→B`, `Option→H→O`.
- Efficient and lightweight, safe to keep running in the background.
- Emergency self-disabling if Excel quits unexpectedly.

## Usage
1. Install [Hammerspoon](https://www.hammerspoon.org/).   
2. Copy the provided `init.lua` into your `~/.hammerspoon/` directory. (Open Finder. Press ⌘ + Shift + G. In the dialog, type ~/.hammerspoon)
  
   2.1 If you want your Borders menu to use the **American keytip layout** (i.e. "O" for Bottom Border, "P" for Top Border, etc.), copy the `init.lua` file from the **“American Layout”** folder instead.
5. Reload Hammerspoon.
6. Open Excel and use the standard macOS equivalents:
   - `Option→H→B` → Borders (with custom KeyTips)
   - `Option→H→O` → Format (with custom KeyTips)
   - `Option→W→F` → Freeze (with custom KeyTips)
   - `Option→H→I` → Insert (with custom KeyTips)
   - `Option→H→D` → Delete (with custom KeyTips)

## Notes
- Designed for Microsoft Excel 365/2024 on macOS in Dark Mode.
- You have to enable Keytips in Preferences→Accessibility
- You have to set your Excel to English

## License
MIT License

