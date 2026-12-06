# StressMonitor (1.0.2)

A small, **100% portable** tool for Windows that shows how hard your PC is working: every processor
thread, memory, disks, network, GPU, handles and processes, live and with a few minutes of history.  
StressMonitor is made to run next to the other PowerTools (CPU-Stress, MemEater, DiskFiller, ...) and
uses so little of the PC itself that it does not disturb the test it watches.

---

## Screenshots

![StressMonitor - CPU-Stress loads 10 threads in the shape of a smiley](./screenshot1.png)

### The compact view

![StressMonitor - the compact view: one line of bars](./screenshot2.png)

---

## Features

- **CPU:** a graph for every processor thread, grouped by core, and a graph of the total.
- **Memory:** RAM and commit charge (RAM plus page file) as bars, and a graph of the RAM in use.
- **Disks:** a graph of each physical disk's active time with its read and write speed, and the free
  space of every drive.
- **Network:** a graph for each network adapter that has had traffic, with the speed in and out. The
  graph scales itself in steps (100 KB/s, 0.5 MB/s, 5 MB/s, 50 MB/s, 500 MB/s, growing with the traffic)
  and shows its top in the upper right corner, so small amounts of traffic show too.
- **GPU:** the load of the busiest GPU engine, as Task Manager shows it (Windows 10 version 1709 and later).
- **System:** the number of processes, threads and handles.
- **History:** the graphs scroll; the newest value is the brighter column on the right. Up to 20 minutes
  are kept at the default speed of one update a second.
- **Colors:** green below 70%, yellow from 70%, red from 90%, the same in every graph and bar.
- **Compact view:** one line of small bars (CPU, RAM, the busiest disk, the busiest adapter, GPU) that
  takes almost no room on the screen.
- **Log to a CSV file:** every value, one row per update, ready for a spreadsheet.
- **Light:** well under 1% of the CPU, and no growth in memory or Windows resources over hours.
- **Portable:** No installation required. Settings are saved in `StressMonitor.ini` next to the EXE;
  nothing is written to the registry.

---

## Usage

Start `StressMonitor.exe`. It begins measuring at once.

**Right-click** anywhere in the window for the options:

- **CPU, Memory, Disks, Network, GPU, System:** show or hide a panel. The other panels take its room.
- **Update every 250 ms ... 5 s:** how often the values are read (1 s by default).
- **Keep this window on top:** keeps StressMonitor in front of other windows.
- **Compact view:** switches between the panels and the single line of bars. In the compact view only the
  window's width can be changed.
- **Log to a CSV file...:** asks for a file and writes a row with every value at each update, until you
  choose **Stop logging** or close StressMonitor. Where the decimal sign is a comma (as in Danish), the
  columns are separated by semicolons, so the file opens directly in a spreadsheet.

The window's position and size, the panels and the options are saved when it closes.

---

## Notes

- The values come from the same Windows counters that Task Manager uses.
- A disk's active time is the share of time it was busy. A network adapter's load is the busier
  direction (in or out) as a share of the adapter's link speed.
- The GPU panel appears only where Windows has the GPU counters (Windows 10 version 1709 and later).
- If the folder of the EXE cannot be written (a CD, a protected folder), the settings are not saved.
- Tested on Windows 10, Windows 11 and Windows XP.

---

## Recent changes

(1.0.2):
- The top of a network graph is now also shown when the graph is low, as when several panels share the
  window's height.

(1.0.1):
- The network graphs scale themselves in steps to the highest value in view and show their top in the
  corner, so small amounts of traffic are visible.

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
