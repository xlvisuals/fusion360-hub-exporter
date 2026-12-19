# fusion360-hub-exporter
Export all Fusion 360 projects and designs from the active hub to disk

## Capabilities
- Lets you pick which projects to export from a checklist (with "Select all" and "Select none")
- Exports every selected project as .f3d, .stp, .stl, and .igs (configurable)
- Exports a screenshot of the project (optional)
- Exports component bodies as .stl (optional)
- Exports component sketches as .dxf (optional)

## How to use:
1. Download and extract
2. Configure export options in Fusion360HubExporter.py
3. Open Fusion 360
4. Click on "Utilities" > "Add-ins" > "Scripts and Add-ins"
5. Click the + button and select the folder with this script
6. Choose the export options, tick the projects you want to export ("Select all" / "Select none" help) and click "Export"
7. Confirm popup that this might take a while
8. Select target folder
9. Wait while fusion opens every selected project and design, exports it, then closes it.

The dialog's options (open documents hidden, screenshots, STEP/STL/IGES formats, sketches, bodies, subcomponents,
max subcomponent count, skip completed designs, skip designs that stalled before) start with the values set at the top of the script.
"Open documents hidden" is faster and keeps Fusion in the background, but no screenshots are taken.

`SKIP_PROJECT_NAMES` and `EXPORT_PROJECT_NAMES` in the script only set which projects start ticked in the checklist.

## Resuming a long export
Each design that exports fully and without errors is recorded in `Fusion360HubExporter_completed.txt` in the output folder.
If you run the script again into the same folder, those designs are skipped (unless a newer version exists), so an
interrupted export continues where it stopped. Delete that file, or set `SKIP_COMPLETED_DESIGNS = False`, to export everything again.

The log records, for every design, how many components were written, how long it took and how many documents were open in Fusion.

## Troubleshooting

### The export stops and Fusion stops responding
On large hubs, Fusion can occasionally stop responding while exporting one particular design. For example, it can hang while writing
the Fusion archive (`.f3d`) and never return. The script waits for each Fusion API call to finish and can't time it out or interrupt it,
so the export stops there.

What to do:
1. Check whether a Fusion message box is open behind the main window or the progress dialog. If so, answer it and the export continues.
2. Otherwise, end Fusion (via Task Manager on Windows, Force Quit on macOS).
3. Open Fusion again and run the script into the same output folder, with "Skip completed designs" and
   "Skip designs that stalled before" ticked.

The design it stalled on is added to `Fusion360HubExporter_stalled.txt` and skipped from then on, unless a newer version exists.
The export carries on with the remaining designs. Remove the design's line from that file to try it again later, as the hang is
sometimes temporary. If a design stalls every time, export it by hand from Fusion.

To find where it stopped, look at the end of the log (`Fusion360HubExporter_<date>.log` in the output folder). The last
"Exporting design ... (opening...)" line names the design, and the lines after it show the step it was on.

### "invalid geometry" errors when writing STL
Fusion can't create an STL mesh for some components, for example ones with damaged or incomplete geometry. The other formats
are still exported, but the design isn't marked as completed, so it is exported again on the next run.

### Names look odd in the log or in file names
Characters other than letters, digits, spaces and dots are replaced by spaces in file and folder names. For example,
`1/4" adapter` becomes `1 4  adapter`. Names are shown in quotes in the log, so a name containing `"` (an inch mark, say)
looks like it has a stray quote. This doesn't affect the export.

## Acknowledgements:
This program is based on the work of Justin Nesselrotte - with gratitude.
https://github.com/Jnesselr/fusion-360-total-exporter
