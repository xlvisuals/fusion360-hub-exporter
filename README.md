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
max subcomponent count, skip completed designs) start with the values set at the top of the script.
"Open documents hidden" is faster and keeps Fusion in the background, but no screenshots are taken.

`SKIP_PROJECT_NAMES` and `EXPORT_PROJECT_NAMES` in the script only set which projects start ticked in the checklist.

## Resuming a long export
Each design that exports fully and without errors is recorded in `Fusion360HubExporter_completed.txt` in the output folder.
If you run the script again into the same folder, those designs are skipped (unless a newer version exists), so an
interrupted export continues where it stopped. Delete that file, or set `SKIP_COMPLETED_DESIGNS = False`, to export everything again.

The log records, for every design, how many components were written, how long it took and how many documents were open in Fusion.
If an export stalls, the last "Exporting design ... (opening...)" line in the log names the design it was on.

## Acknowledgements:
This program is based on the work of Justin Nesselrotte - with gratitude.
https://github.com/Jnesselr/fusion-360-total-exporter
