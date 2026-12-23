# DiskFiller (1.1.2)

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

### Advanced mode: a disk quota for one user

![DiskFiller - advanced mode with a quota held on G:](./screenshot3.png)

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
- **Advanced mode (admin):** make an NTFS drive look full to your user account with a disk quota, without
  reserving any space at all (see below).
- **Any number of drives:** the drive list scrolls, and the window can be made larger.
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

## Advanced mode

Click **Advanced mode (admin)...** to restart DiskFiller with admin rights (Windows asks first; if you say
no, nothing changes). Drives you have filled are handed over: the new window fills them again to the same
targets. In advanced mode the title ends in "Admin" and the **Use a quota** option appears.

With **Use a quota**, Fill does not reserve any space. It sets an NTFS disk quota for your user account,
just above what your files already use, so that **your** programs see the target as the free space and get
"disk full" when they try to write more. Everything else works as before: Used or Free, Hold at target
(the limit moves as your files grow or shrink), Release, and closing the window removes the quota.

- Only your user account is limited. Windows itself, programs running as admin and other users still see
  the real free space.
- Only NTFS drives have quotas.
- The first time a drive gets a quota, Windows counts every file on it before the quota works. On a big
  drive this can take a while; DiskFiller shows it in the status bar and waits (up to 5 minutes).
- For your account, Explorer shows the drive as only as large as the limit (for example "200 MB free of
  2.5 GB" becomes "200 MB free of 200 MB").
- A quota is kept by Windows even if DiskFiller is killed. Before changing anything, DiskFiller writes down
  the drive's quota settings, and the next start offers to put them back.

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
- Tested on Windows 10 and Windows 11.

---

## Recent changes

(1.1.2):
- Fixed: a possible crash when the program closes. The common controls library now stays loaded until the
  program has ended.

(1.1.1):
- Fixed: on Windows XP the program stopped at once with "Run-time error 50003". Its icon now also has
  256-color images, which XP can load.

(1.1.0):
- Advanced mode: a button restarts DiskFiller with admin rights and hands the filled drives over. As admin,
  "Use a quota" makes an NTFS drive look full to your user account with a disk quota instead of filler files.
- The drive list scrolls when the drives do not fit, and the window can be resized. It no longer grows with
  the number of drives; its size is saved.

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
