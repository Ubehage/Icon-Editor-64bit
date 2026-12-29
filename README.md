# <img src="media/icon.png" alt="" width="32" height="32"> Icon Editor

Icon Editor is a program for Windows and Linux for drawing and editing icons, cursors and animated cursors. It can also take icons
out of Windows programs and libraries.

![Icon Editor with its own icon open: the tools and the list of sizes on the left, the drawing in the middle, the preview and the colours on the right](media/screenshot.png)

The finished program is in this repository. It is a single file, and there is nothing to install:

- **Windows:** copy [`build/IconEditor.exe`](build/IconEditor.exe) (about 2 MB) to any folder and start it.
- **Linux:** copy [`build/IconEditor`](build/IconEditor) (about 4 MB) to any folder, make it executable with `chmod +x IconEditor`, and
  start it with `./IconEditor`.

Published versions will be on the *Releases* page.

## What it can do

- **Icons, cursors and animated cursors.** Opens and saves `.ico`, `.cur` and `.ani`. Each file gets its own tab.
- **All the sizes of an icon in one file.** Add a size, empty or made from another one, and edit each on its own.
- **Icons from programs.** Open an `.exe`, `.dll`, `.ocx`, `.icl` or a similar file and choose from the icons and cursors in it.
  16-, 32- and 64-bit files work. The program file is only read; it is never started or changed.
- **Drawing.** Pencil, eraser, fill, colour picker, line, rectangle, ellipse and text, with four brush sizes. Select, move, cut,
  copy and paste, flip and turn, undo and redo.
- **Transparency.** Every colour has an opacity from 0 to 255. The preview shows the image on a light, a coloured and a dark
  background.
- **Cursors.** Set the hotspot, and try the cursor with your own mouse before you save it.
- **Animation.** Add, copy, move and remove frames, give each its own time, play the result, and let the previous frame shine
  through while you draw.
- **Light or dark colours**, under *View > Dark Colours*.

## Old formats

Icons with 2, 16 or 256 colours open normally, but files are always saved with 32-bit colour. Your originals are safe: when a file is
in an old format, *Save* opens *Save As*, and nothing is replaced unless you choose to.

Some old icons contain the same size in several colour depths. When you save one, only the image with the most colours is kept for each
size, together with any image you changed. A yellow note above the drawing tells you when this applies.

## Mouse and keyboard

| To do this | Use |
| --- | --- |
| Draw with the first or the second colour | Left or right mouse button |
| Draw a straight line, a square or a circle | Hold <kbd>Shift</kbd> with the line, rectangle or ellipse tool |
| Zoom | <kbd>Ctrl</kbd> + mouse wheel, or <kbd>+</kbd> and <kbd>-</kbd>; <kbd>0</kbd> fits the window |
| Move the view | Drag with the middle mouse button, or use the wheel |
| Move a selection by one pixel | Arrow keys |
| Show or hide the pixel grid | <kbd>G</kbd> |

Each tool also has a letter:

| Key | Tool | Key | Tool |
| --- | --- | --- | --- |
| <kbd>S</kbd> | Select | <kbd>L</kbd> | Line |
| <kbd>M</kbd> | Move | <kbd>R</kbd> | Rectangle |
| <kbd>P</kbd> | Pencil | <kbd>O</kbd> | Ellipse |
| <kbd>E</kbd> | Eraser | <kbd>T</kbd> | Text |
| <kbd>F</kbd> | Fill | <kbd>H</kbd> | Hotspot (cursors only) |
| <kbd>I</kbd> | Pick a colour | | |

## Good to know

- Icon Editor is 64-bit. It has been tested on Windows 10 and on Linux Mint 22.2 with the Xfce desktop.
- On Linux, the box where you try a cursor shows it in black and white, at 32 x 32 pixels. The preview and the saved file have the
  right colours and sizes.
- On Linux, an image you copy keeps its transparency inside Icon Editor, but other programs get it on a white background.
- A half-transparent colour replaces what is underneath; it does not blend with it.
- In the dark theme, the title bar and the menus stay light.



| Folder | Contents |
| --- | --- |
| `build` | The finished program |
| `src` | The source code and the program icon |
| `tests` | A test that saves and reopens real files and compares every pixel, and tools for testing in a virtual machine |
| `design` | The first draft of the window and the drawings of the icon |
| `docs` | Notes about the compiler |
| `ube` | The copy of the compiler |

The PNG code, the tabs and the toolbar come from UBE, which has the MIT License.
