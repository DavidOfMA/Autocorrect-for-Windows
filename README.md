# AutoCorrect for Windows

An AutoHotkey v2 script that fixes common typos as you type, in almost any Windows program. Type `teh` and it becomes `the`; type `recieve` and it becomes `receive`.

It comes with about 4,800 corrections. You can switch it off in programs that have their own autocorrect (such as Microsoft Word), bring in your existing Word AutoCorrect entries, and add new corrections with a keyboard shortcut.

Everything runs on your own computer. Nothing you type is sent anywhere.

## Features

- **Works almost everywhere:** browsers, email, chat apps, Notepad and most other programs.
- **About 4,800 corrections** of common misspellings, plus accents on borrowed words (`cafe` → `café`, `naive` → `naïve`) and capitals on days and months.
- **Switch it off in chosen programs:** Word is excluded by default; add others with one line.
- **Import your Word AutoCorrect entries** with a short Word macro (see below).
- **Add a correction in seconds:** select a misspelled word, press the shortcut (Win+W by default) and type the correct spelling. It works straight away and is saved for next time.
- **Change the shortcut from the tray menu,** in case Win+W is taken on your computer.
- **Keeps your capitals:** `teh` → `the`, `Teh` → `The`, `TEH` → `THE`.

## Requirements

- Windows 10 or 11
- [AutoHotkey](https://www.autohotkey.com/) **v2.0** (not v1.1)

## Installation

1. Download and install AutoHotkey v2.0 from [autohotkey.com](https://www.autohotkey.com/).
2. Download `AutoCorrect.ahk` and save it in a folder where it can stay, such as Documents.
3. Double-click `AutoCorrect.ahk`. A green **H** icon appears in the system tray (you may need to click the **^** arrow to see it).
4. Test it: open Notepad, type `teh` and a space. It should change to `the`.

**To start it automatically with Windows:** press Win+R, type `shell:startup` and press Enter. Right-click `AutoCorrect.ahk`, choose **Copy**, then right-click inside the folder that opened and choose **Paste shortcut**.

## Using it

### Add a correction

Select a misspelled word in any program and press **Win+W** (or the shortcut you chose). A box opens with the word filled in; type the correct spelling and press Enter. A short "Added" message confirms it.

- With nothing selected, the box asks you to type the misspelling first.
- Type the correction in lowercase unless the word is always capitalized (such as a name). The script matches your capitals when it corrects.
- You can also choose **Add correction** from the tray icon's menu.

### Change the shortcut

Right-click the tray icon and choose **Change shortcut...**. Type the new shortcut in AutoHotkey notation: the modifier symbols first, then the key, with no spaces or plus signs.

| Symbol | Key   |
|--------|-------|
| `#`    | Win   |
| `^`    | Ctrl  |
| `!`    | Alt   |
| `+`    | Shift |

Examples: `#w` (Win+W), `^!+w` (Ctrl+Alt+Shift+W), `#+w` (Win+Shift+W), `ScrollLock`, `Pause`, `F13`.

Your choice takes effect at once and is saved in `AutoCorrectSettings.ini` in your Documents folder, so it is kept when you update the script.

### Pause autocorrect

Right-click the tray icon and choose **Suspend Hotkeys**. Choose it again to turn autocorrect back on.

### Turn it off in a program

Right-click `AutoCorrect.ahk`, choose **Edit in Notepad**, and find the section **PROGRAMS WHERE AUTOCORRECT IS OFF**. Copy the Word line and change the program name. You can find a program's name in Task Manager, on the **Details** tab. Save the file, then right-click the tray icon and choose **Reload Script**.

### Stop a correction you don't want

Edit the script, find the line for that correction, and put a `;` at the start of it. Save, then reload.

## Importing your Word AutoCorrect entries

This Word macro saves your AutoCorrect entries to `WordAutoCorrect.txt` in your Documents folder. The script loads that file every time it starts.

1. Download `ExportAutoCorrectForAHK.bas` from this repository.
2. In Word, press **Alt+F11** to open the VBA editor.
3. In the left pane, click **Normal**, then choose **File > Import File** and select the downloaded file.
4. Double-click the new module (under **Normal > Modules**), click inside the macro and press **F5**.
5. Right-click the tray icon and choose **Reload Script**.

Run the macro again whenever you add entries in Word: press **Alt+F11**, open the module and press **F5**.

If you'd rather not download the file: in step 3, choose **Insert > Module** instead of **File > Import File**, paste the macro below into the window that opens, and continue with step 4.

```vba
Sub ExportAutoCorrectForAHK()
    Dim e As AutoCorrectEntry, s As String, v As String
    Dim n As Long, skipped As Long, path As String, st As Object
    For Each e In Application.AutoCorrect.Entries
        If e.RichText Or InStr(e.Name, vbTab) > 0 Then
            skipped = skipped + 1
        Else
            v = Replace(Replace(Replace(e.Value, vbCrLf, "`n"), vbCr, "`n"), vbLf, "`n")
            s = s & e.Name & vbTab & v & vbLf
            n = n + 1
        End If
    Next e
    path = CreateObject("WScript.Shell").SpecialFolders("MyDocuments") & "\WordAutoCorrect.txt"
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText s
    st.SaveToFile path, 2
    st.Close
    MsgBox n & " entries exported to " & path & vbCr & skipped & " formatted entries skipped."
End Sub
```

Formatted entries (with bold, pictures and so on) can't be carried over; the message box tells you how many were skipped. Word's built-in entries come along too, since Word doesn't keep them separate from yours.

## Files it uses

All in your Documents folder. If a file isn't there, the script skips it.

| File | What it holds |
|------|---------------|
| `MyCorrections.txt` | Corrections you add with the shortcut |
| `WordAutoCorrect.txt` | Entries exported from Word by the macro |
| `AutoCorrectSettings.ini` | Your chosen shortcut |

These are kept separate from the script, so you can replace `AutoCorrect.ahk` with a newer version without losing anything.

**When the same misspelling appears in more than one place,** the later source wins: built-in list, then Word entries, then corrections you added with the shortcut.

## Troubleshooting

**The shortcut does nothing, or opens something else.** Another program may be using the same keys. On Windows 10, Win+W opens Windows Ink Workspace; on Windows 11 it opens Widgets. Either change the shortcut from the tray menu, or turn the Windows feature off. For Ink Workspace, in the Group Policy editor go to **Computer Configuration > Administrative Templates > Windows Components > Windows Ink Workspace**, open **Allow Windows Ink Workspace**, set it to **Enabled**, choose **Disabled** in its options, then sign out and back in. (Setting the policy itself to Disabled does not turn the workspace off.)

**The shortcut works only some of the time.** Keyboard and mouse utilities such as PowerToys can intercept the keys first. Close them one at a time to find out which one, then change the shortcut. To see what the script receives, right-click the tray icon, choose **Open**, then **View > Key history and script info**. A key marked `h` was caught by the script.

**Another program's shortcut fires when you use this one.** Programs that react to Ctrl+Win (such as SystemTrayMenu) can be triggered by the way Windows handles the Win key. Change that program's shortcut, or choose a shortcut here without the Win key.

**Nothing is corrected in a particular program.** Windows does not let the script type into programs running as administrator unless the script also runs as administrator.

## Acknowledgements

- **Jim Biancolo** wrote the original AutoCorrect.ahk (2006–2007), the source of the correction list. His script was distributed by the AutoHotkey project.
- **Wikipedia contributors** compiled the [Lists of common misspellings](https://en.wikipedia.org/wiki/Wikipedia:Lists_of_common_misspellings), on which most of the list is based.
- The original script also credits the Microsoft Office AutoCorrect list, a script by jaco0646 on the AutoHotkey forum, the OpenOffice AutoCorrect list, a TextTrust press release, and suggestions from users.
- **[AutoHotkey](https://www.autohotkey.com/)**, by Chris Mallett, Steve Gray (Lexikos) and contributors, which runs the script.
- This version (the AutoHotkey v2 conversion, program exclusions, Word import, the add-a-correction shortcut and the shortcut settings) was written with **Claude**, an AI model made by [Anthropic](https://www.anthropic.com/).

## License

The script's code is released under the MIT License. The correction list is derived from Wikipedia and is released under the Creative Commons Attribution-ShareAlike 4.0 license. See [LICENSE.txt](LICENSE.txt) for details.
