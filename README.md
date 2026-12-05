# DiskFiller (1.0.0)

A small, **100% portable** tool for Windows that makes a drive look full, so you can test how your PC and
your programs behave when the disk runs out of space.  
DiskFiller fills a drive in seconds **without writing the data**, keeps it at the level you choose, and
gives all the space back with one click.

---

## Screenshots

### Two drives filled and held

![DiskFiller - two drives filled and held](./screenshot1.png)

### The Windows drive must be allowed first

![DiskFiller - warning for the Windows drive](./screenshot2.png)

---

## Features

- **Fill without writing:** Windows sees the space as used, but almost nothing is written to the disk.
  Filling a whole drive takes a second and does not wear out an SSD.
- **Choose the level:** fill a drive to a percentage of its size (for example 99% used), or until only a
  given number of MB is left free.
- **Hold at target:** while other programs write or delete files, DiskFiller grows or shrinks its filler
  every second, so the free space stays where you put it.
- **Several drives at once:** fill and release each drive on its own; the list shows how full every drive is.
- **Always cleans up:** closing the window gives every drive its space back. Even if DiskFiller is killed or
  crashes, Windows frees the space by itself.
- **Protects the Windows drive:** filling the drive Windows runs from must be allowed first, every time.
- **Portable:** No installation required. Preferences are saved in the Windows registry for your
  convenience, but no other changes are made to your PC.

---

## Usage

1. **Select a drive** in the list on the left.
2. **Set the fill target:**
   - **Used:** how full the drive should be, in percent of its size.
   - **Free:** how many MB should stay free.

   Below the target you can see how much space DiskFiller will reserve.
3. **Choose your options (optional):**
   - **Hold at target:** keeps the free space at the target while other programs use the drive.
   - **Keep window on top:** keeps DiskFiller in front of other windows.
4. **Click Fill:** the drive is filled to the target. You can change the target and click Fill again at
   any time.
5. **Click Release** to give the space back, or simply close DiskFiller.

---

## How it works

DiskFiller creates large files in a folder named `DiskFiller.tmp` on the drive and sets their size without
writing anything into them. The files are opened so that Windows deletes them as soon as DiskFiller lets go
of them, whether it is closed, killed or crashes.

- Works on drives formatted with **NTFS**, **FAT32** and **exFAT**. Other file systems (such as the old FAT)
  and read-only drives are refused, because filling them would mean writing the data.
- On FAT32 a few MB are written to update the file system's tables. On NTFS and exFAT almost nothing is
  written.
- If a filled drive is removed, DiskFiller releases it.
- If DiskFiller finds files left behind by an earlier run that could not clean up, it offers to delete
  them when it starts.

---

## Notes

- **A full Windows drive can make Windows and your programs stop working** until space is freed again.
  Fill it only when you mean to, and keep DiskFiller open so that you can release it.
- Programs that are writing to a drive while it is filled may fail or lose data. That is what you test
  with DiskFiller, so don't fill a drive that holds work you can't lose.
- Tested on Windows 10.

---

## Recent changes

(1.0.0):
- First release.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  
[GitHub Profile](https://github.com/Ubehage)
