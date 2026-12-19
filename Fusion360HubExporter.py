#!/usr/bin/python3
# -*- coding: utf-8 -*-

# Export all Fusion 360 projects and designs from the active hub to disk
# - Exports components as .f3d, .stp, .stl, and .igs
# - Exports a screenshot of the project (optional)
# - Exports component bodies as .stl (optional)
# - Exports component sketches as .dxf (optional)

# How to use:
# 0. Configure export options in this script (below)
# 1. Open Fusion 360
# 2. Click on "Utilities" > "Add-ins" > "Scripts and Add-ins"
# 3. Click the + button and select the folder with this script
# 4. Choose the export options, tick the projects to export ("Select all" / "Select none" help) and click "Export"
# 5. Confirm popup that this might take a while
# 6. Select target folder
# 7. Wait while fusion opens every selected project and design, exports it, then closes it.

# Acknowledgements:
# This program is based on the work of Justin Nesselrotte - with gratitude.
# https://github.com/Jnesselr/fusion-360-total-exporter

__author__ = "Xlvisuals Limited"
__license__ = "MIT"
__date__ = "2026-12-19"

# Options:
# The projects to export, and most options below, are chosen in a dialog when the script starts.
# The values below are what that dialog starts with.
# The two lists below only set which projects are ticked when that dialog opens.
# Only set SKIP_PROJECT_NAMES or EXPORT_PROJECT_NAMES, not both.
SKIP_PROJECT_NAMES = []  # If set, projects with names in this list start unticked.
EXPORT_PROJECT_NAMES = []  # If set, only projects with names in this list start ticked. Leave empty to tick all. Ignored if SKIP_PROJECT_NAMES is set.
EXPORT_COMPONENT_FORMATS = ['stp', 'stl', 'igs']  # supported: 'stp', 'stl', 'igs'
OPEN_DOCUMENTS_HIDDEN = False  # Faster and keeps Fusion in the background, but no screenshots.
EXPORT_SCREENSHOT = True  # Ignored when OPEN_DOCUMENTS_HIDDEN is True.
EXPORT_SKETCHES = True
EXPORT_BODIES = False  # Export each component body
EXPORT_SUBCOMPONENTS = True
MAX_SUBCOMPONENT_COUNT = 300  # more than this and we don't export subcomponents at all.
EXPORT_DUPLICATE_COMPONENTS = False  # If False, a component used several times in a design is exported once (where it is first found), not once per occurrence.
SKIP_COMPLETED_DESIGNS = True  # If True, designs that an earlier run fully exported to the same folder are skipped, unless they have a newer version since.
COMPLETED_LIST_FILENAME = 'Fusion360HubExporter_completed.txt'  # Written to the output folder; delete it to export everything again.
SKIP_STALLED_DESIGNS = True  # If True, designs that stalled (or Fusion was closed while exporting them) in an earlier run are skipped, unless they have a newer version since.
STALLED_LIST_FILENAME = 'Fusion360HubExporter_stalled.txt'  # Written to the output folder; delete a line (or the file) to try that design again.
IN_PROGRESS_FILENAME = 'Fusion360HubExporter_in_progress.txt'  # Names the design being exported; left behind if Fusion stalls or is closed.
OVERWRITE_EXISTING = True
LOGGER_NAME = "Fusion360 Hub Exporter"

# Ids used for the project selection dialog
SELECT_CMD_ID = "Fusion360HubExporterSelectProjects"
SUPPORTED_FORMATS = [('stp', 'STEP (.stp)'), ('stl', 'STL (.stl)'), ('igs', 'IGES (.igs)')]
START_EXPORT_EVENT_ID = "Fusion360HubExporterStartExport"

# Imports
from logging import Logger, FileHandler, Formatter
from datetime import datetime
import html
import os
import sys
import re

try:
    # Wrap Fusion SDK import in try/except so we can log in case it fails.
    import adsk.core, adsk.fusion, adsk.cam, traceback


    class Fusion360HubExporter(object):

        def __init__(self, app, options=None):
            # options: dict chosen in the selection dialog; keys missing from it use the defaults at the top.
            options = options or {}
            self.app = app
            self.active_hub_name = app.data.activeHub.name  # can only open designs from active hub
            self.ui = self.app.userInterface
            self.data = self.app.data
            self.documents = self.app.documents
            self.log = Logger(LOGGER_NAME)
            self.num_issues = 0
            self.was_cancelled = False
            self.selected_project_ids = set()  # ids of the projects ticked in the selection dialog
            self.open_hidden = options.get('open_hidden', OPEN_DOCUMENTS_HIDDEN)
            # Screenshots need a visible document, so they are off whenever documents are opened hidden.
            self.export_screenshot = options.get('export_screenshot', EXPORT_SCREENSHOT) and not self.open_hidden
            self.export_formats = list(options.get('export_formats', EXPORT_COMPONENT_FORMATS))
            self.export_bodies = options.get('export_bodies', EXPORT_BODIES)
            self.export_sketches = options.get('export_sketches', EXPORT_SKETCHES)
            self.export_subcomponents = options.get('export_subcomponents', EXPORT_SUBCOMPONENTS)
            self.max_subcomponent_count = options.get('max_subcomponent_count', MAX_SUBCOMPONENT_COUNT)
            self.overwrite_existing = OVERWRITE_EXISTING
            self.export_duplicate_components = EXPORT_DUPLICATE_COMPONENTS
            self.skip_completed = options.get('skip_completed', SKIP_COMPLETED_DESIGNS)
            self.skip_stalled = options.get('skip_stalled', SKIP_STALLED_DESIGNS)
            self.stalled_list_path = None
            self.in_progress_path = None
            self.stalled = {}  # DataFile id -> version number that stalled in an earlier run
            self.num_skipped_stalled = 0
            self.completed_list_path = None
            self.completed = {}  # DataFile id -> version number fully exported by an earlier run
            self.exported_components = set()  # components already written for the current design
            self.component_count = 0  # components written for the current design
            self.design_errors = 0  # errors for the current design; it is only marked complete if 0
            self.progress_dialog = None
            self.file_handler = None

        def __enter__(self):
            return self

        def __exit__(self, exc_type, exc_val, exc_tb):
            pass

        def run(self, selected_project_ids):
            # Only the projects ticked in the selection dialog are exported.
            # No selection means nothing is exported (never "export everything").
            self.selected_project_ids = set(selected_project_ids or [])
            if not self.selected_project_ids:
                self.ui.messageBox("No projects were selected, so nothing was exported.")
                return

            self.ui.messageBox(
                "This plugin will block Fusion while it opens and close every project for export.\n\n" \
                "Exporting your designs will take a while, depending on how many you have.\n\n" \
                "You can cancel at any time.\n\n" \
                )

            output_path = self._ask_for_output_path()

            if output_path is None:
                return

            now = datetime.now().strftime('%Y-%m-%d')
            self.file_handler = FileHandler(os.path.join(output_path, 'Fusion360HubExporter_{}.log'.format(now)),
                                            encoding='utf-8')
            self.file_handler.setFormatter(Formatter('%(asctime)s - %(levelname)s - %(message)s'))
            self.log.addHandler(self.file_handler)

            try:
                self.log.info("Starting export.")
                self.log.info("Python version: {}".format(sys.version))
                self.log.info(
                    "Options: open hidden={}, screenshots={}, formats={}, sketches={}, bodies={}, "
                    "subcomponents={} (max {}), skip completed={}, skip stalled={}, overwrite={}, duplicate components={}".format(
                        self.open_hidden, self.export_screenshot, ",".join(self.export_formats) or "none",
                        self.export_sketches, self.export_bodies, self.export_subcomponents,
                        self.max_subcomponent_count, self.skip_completed, self.skip_stalled, self.overwrite_existing,
                        self.export_duplicate_components))

                self.completed_list_path = os.path.join(output_path, COMPLETED_LIST_FILENAME)
                if self.skip_completed:
                    self._load_completed_list()

                self.stalled_list_path = os.path.join(output_path, STALLED_LIST_FILENAME)
                self.in_progress_path = os.path.join(output_path, IN_PROGRESS_FILENAME)
                self._recover_in_progress()
                if self.skip_stalled:
                    self.stalled = self._read_id_version_file(self.stalled_list_path)
                    if self.stalled:
                        self.log.info("{} design(s) stalled in an earlier run and will be skipped unless changed (see \"{}\").".format(
                            len(self.stalled), self.stalled_list_path))

                try:
                    self._export_data(output_path)
                finally:
                    if self.progress_dialog is not None:
                        try:
                            self.progress_dialog.hide()
                        except Exception:
                            pass

                self.log.info("Done exporting!")
            finally:
                self.log.removeHandler(self.file_handler)
                self.file_handler.close()

            stalled_note = ""
            if self.num_skipped_stalled:
                stalled_note = "\n\n{} design(s) were skipped because they stalled in an earlier run. " \
                               "They are listed in {}.".format(self.num_skipped_stalled, STALLED_LIST_FILENAME)

            if self.was_cancelled:
                self.ui.messageBox("Cancelled!" + stalled_note)
            elif self.num_issues > 0:
                self.ui.messageBox(
                    "The exporting process ran into {num_issues} issue{english_plurals}. Please check the log for more information".format(
                        num_issues=self.num_issues,
                        english_plurals="s" if self.num_issues > 1 else ""
                    ) + stalled_note)
            else:
                self.ui.messageBox("Export finished successfully." + stalled_note)

        def _export_data(self, output_path):
            self.progress_dialog = self.ui.createProgressDialog()
            self.progress_dialog.show("Exporting data!", "", 0, 1, 1)

            all_hubs = self.data.dataHubs
            for hub_index in range(all_hubs.count):
                hub = all_hubs.item(hub_index)

                if hub.name == self.active_hub_name:
                    self.log.info("Exporting hub \"{}\"".format(hub.name))

                    all_projects = hub.dataProjects
                    num_selected = len(self.selected_project_ids)
                    num_done = 0
                    for project_index in range(all_projects.count):
                        if self.was_cancelled or self.progress_dialog.wasCancelled:
                            self.log.info("The process was cancelled!")
                            self.was_cancelled = True
                            return

                        files = []
                        project = all_projects.item(project_index)

                        if project.id not in self.selected_project_ids:
                            self.log.info("Not exporting project \"{}\" as it was not selected.".format(project.name))
                        else:
                            num_done += 1
                            self.log.info("Exporting project \"{}\"".format(project.name))

                            folder = project.rootFolder

                            files.extend(self._get_files_for(folder))

                            self.progress_dialog.message = "Project: {} of {} ({})\nExporting design %v of %m".format(
                                num_done,
                                num_selected,
                                project.name
                            )
                            self.progress_dialog.maximumValue = len(files)
                            self.progress_dialog.reset()

                            if not files:
                                self.log.info("No files to export for this project")
                                continue

                            for file_index in range(len(files)):
                                if self.was_cancelled or self.progress_dialog.wasCancelled:
                                    self.log.info("The process was cancelled!")
                                    self.was_cancelled = True
                                    return

                                file: adsk.core.DataFile = files[file_index]
                                self.progress_dialog.progressValue = file_index + 1
                                self._export_design(output_path, file)
                            self.log.info("Finished exporting project \"{}\".\n\n".format(project.name))
                    self.log.info("Finished exporting hub \"{}\"\n".format(hub.name))
                else:
                    self.log.info(
                        "Skipping inactive hub \"{}\" - Fusion can only open documents from the active hub.".format(
                            hub.name)
                    )

        def _ask_for_output_path(self):
            folder_dialog = self.ui.createFolderDialog()
            folder_dialog.title = "Where do you want to save the exported projects?"
            dialog_result = folder_dialog.showDialog()
            if dialog_result != adsk.core.DialogResults.DialogOK:
                return None

            output_path = folder_dialog.folder

            return output_path

        def _load_completed_list(self):
            # Each line: <DataFile id> TAB <version number> TAB <design name>
            self.completed = {}
            if not os.path.exists(self.completed_list_path):
                return
            try:
                with open(self.completed_list_path, 'r', encoding='utf-8') as f:
                    for line in f:
                        parts = line.rstrip('\n').split('\t')
                        if len(parts) >= 2 and parts[0]:
                            try:
                                self.completed[parts[0]] = int(parts[1])
                            except ValueError:
                                pass  # ignore malformed lines; that design is exported again
                self.log.info("{} designs were fully exported by an earlier run and will be skipped unless changed.".format(
                    len(self.completed)))
            except Exception as e:
                self.completed = {}
                self.log.warning("Could not read \"{}\", exporting all designs: {}".format(self.completed_list_path, e))

        def _read_id_version_file(self, path):
            # Each line: <DataFile id> TAB <version number> TAB <design name>. Returns {id: version}.
            result = {}
            if not path or not os.path.exists(path):
                return result
            try:
                with open(path, 'r', encoding='utf-8') as f:
                    for line in f:
                        parts = line.rstrip('\n').split('\t')
                        if len(parts) >= 2 and parts[0]:
                            try:
                                result[parts[0]] = int(parts[1])
                            except ValueError:
                                pass  # ignore malformed lines
            except Exception as e:
                self.log.warning("Could not read \"{}\": {}".format(path, e))
                return {}
            return result

        def _id_version_line(self, file: adsk.core.DataFile):
            return "{}\t{}\t{}\n".format(file.id, file.versionNumber, file.name.replace('\t', ' ').replace('\n', ' '))

        def _recover_in_progress(self):
            # An in-progress file left behind means the previous run never finished that design:
            # Fusion stalled on it, crashed, or was closed. Record it as stalled so it can be skipped.
            if not os.path.exists(self.in_progress_path):
                return
            try:
                with open(self.in_progress_path, 'r', encoding='utf-8') as f:
                    line = f.readline()
                if line.strip():
                    with open(self.stalled_list_path, 'a', encoding='utf-8') as f:
                        f.write(line if line.endswith('\n') else line + '\n')
                    name = line.rstrip('\n').split('\t')[-1]
                    self.log.warning("The previous run did not finish design \"{}\" (Fusion stalled or was closed). "
                                     "Added it to \"{}\".".format(name, self.stalled_list_path))
                os.remove(self.in_progress_path)
            except Exception as e:
                self.log.warning("Could not process \"{}\": {}".format(self.in_progress_path, e))

        def _set_in_progress(self, file: adsk.core.DataFile):
            try:
                with open(self.in_progress_path, 'w', encoding='utf-8') as f:
                    f.write(self._id_version_line(file))
            except Exception as e:
                self.log.warning("Could not write \"{}\": {}".format(self.in_progress_path, e))

        def _clear_in_progress(self):
            try:
                if os.path.exists(self.in_progress_path):
                    os.remove(self.in_progress_path)
            except Exception as e:
                self.log.warning("Could not remove \"{}\": {}".format(self.in_progress_path, e))

        def _mark_completed(self, file: adsk.core.DataFile):
            try:
                with open(self.completed_list_path, 'a', encoding='utf-8') as f:
                    f.write(self._id_version_line(file))
                self.completed[file.id] = file.versionNumber
            except Exception as e:
                self.log.warning("Could not record \"{}\" as completed: {}".format(file.name, e))

        def _component_key(self, component: adsk.fusion.Component):
            try:
                return component.id
            except Exception:
                return component.name

        def _get_files_for(self, folder):
            files = []
            try:
                for file in folder.dataFiles:
                    files.append(file)

                for sub_folder in folder.dataFolders:
                    files.extend(self._get_files_for(sub_folder))
            except Exception as e:
                self.log.error("Exception getting files: {}".format(e))

            return files

        def _export_design(self, root_folder, file: adsk.core.DataFile):
            if file.fileExtension != "f3d" and file.fileExtension != "f3z":
                self.log.info("Not exporting \"{}\" (file is not a Fusion Design)".format(file.name))
                return

            if self.skip_completed:
                try:
                    if self.completed.get(file.id) == file.versionNumber:
                        self.log.info("Skipping design \"{}\" (version {} already exported by an earlier run)".format(
                            file.name, file.versionNumber))
                        return
                except Exception as e:
                    self.log.warning("Could not check whether \"{}\" was already exported: {}".format(file.name, e))

            if self.skip_stalled:
                try:
                    if self.stalled.get(file.id) == file.versionNumber:
                        self.num_skipped_stalled += 1
                        self.log.warning("Skipping design \"{}\" (version {} stalled in an earlier run; remove it from "
                                         "\"{}\" to try again)".format(file.name, file.versionNumber, self.stalled_list_path))
                        return
                except Exception as e:
                    self.log.warning("Could not check whether \"{}\" stalled before: {}".format(file.name, e))

            self.log.info("Exporting design \"{}\" (opening...)".format(file.name))
            self._set_in_progress(file)

            started = datetime.now()
            issues_before = self.num_issues
            self.design_errors = 0
            self.exported_components = set()
            self.component_count = 0
            opened_ok = False

            document = None
            try:
                # A hidden document has no window, so Fusion doesn't come to the front for it.
                document = self.documents.open(file, not self.open_hidden)
                if document is None:
                    raise Exception("Documents.open returned None")
                if not self.open_hidden:
                    document.activate()
                opened_ok = True
            except BaseException as ex:
                self.num_issues += 1
                self.log.exception("Opening {} failed!".format(file.name), exc_info=ex)
                try:
                    if document is not None:
                        document.close(False)
                except BaseException as ex:
                    self.num_issues += 1
                    self.log.exception("Failed to close \"{}\"".format(file.name), exc_info=ex)
                self._clear_in_progress()
                adsk.doEvents()
                return

            try:
                file_folder = file.parentFolder
                file_folder_path = self._cleanup_name(file_folder.name)

                while file_folder.parentFolder is not None:
                    file_folder = file_folder.parentFolder
                    file_folder_path = os.path.join(self._cleanup_name(file_folder.name), file_folder_path)

                parent_project = file_folder.parentProject
                parent_hub = parent_project.parentHub

                file_folder_path = str(self._create_path(
                    root_folder,
                    "Hub {}".format(self._cleanup_name(parent_hub.name)),
                    "Project {}".format(self._cleanup_name(parent_project.name)),
                    file_folder_path,
                    self._cleanup_name(file.name) + "." + file.fileExtension
                ))

                if not os.path.exists(file_folder_path):
                    self.num_issues += 1
                    self.log.error("Couldn't make root folder \"{}\"".format(file_folder_path))
                    return

                self.log.info("Writing to \"{}\"".format(file_folder_path))
                file_export_path = os.path.join(file_folder_path, self._cleanup_name(file.name))
                file_screenshot_path = os.path.join(file_folder_path, self._cleanup_name(file.name) + ".png")

                if self.export_screenshot:
                    if self.overwrite_existing or not os.path.exists(file_screenshot_path):
                        try:
                            # write screenshot
                            self.app.activeViewport.refresh()
                            adsk.doEvents()
                            self.app.activeViewport.saveAsImageFile(file_screenshot_path, 1024, 1024)
                            self.log.info("Screenshot saved to \"{}\"".format(file_screenshot_path))
                        except Exception as e:
                            self.log.warning("Error saving screenshot to {}: {}".format(file_screenshot_path, e))
                    else:
                        self.log.info("Screenshot file \"{}\" already exists.".format(file_screenshot_path))

                try:
                    fusion_document: adsk.fusion.FusionDocument = adsk.fusion.FusionDocument.cast(document)
                    design: adsk.fusion.Design = fusion_document.design
                    export_manager: adsk.fusion.ExportManager = design.exportManager

                    # Write f3d/f3z file
                    self.log.info("Writing Fusion archive \"{}\"".format(file_export_path))
                    options = export_manager.createFusionArchiveExportOptions(file_export_path)
                    export_manager.execute(options)

                    # Write components
                    try:
                        self._write_component(file_folder_path, design.rootComponent)
                    except Exception as e:
                        self.num_issues += 1
                        self.log.error("Error saving components to {}: {}".format(file_folder_path, e))

                except Exception as e:
                    self.num_issues += 1
                    self.log.error("Error saving design to {}: {}".format(file_export_path, e))

                self.log.info("Finished exporting file \"{}\"".format(file.name))
            except Exception as ex:
                self.num_issues += 1
                self.log.error("Error working on {}: {}".format(file.name, ex))

            finally:
                try:
                    if document is not None:
                        document.close(False)
                except BaseException as ex:
                    self.num_issues += 1
                    self.log.exception("Failed to close \"{}\"".format(file.name), exc_info=ex)

                self._clear_in_progress()

                # Let Fusion finish closing the document and process its UI events before
                # opening the next one, so closed documents don't pile up during a long run.
                adsk.doEvents()

                seconds = (datetime.now() - started).total_seconds()
                self.log.info("Design \"{}\": {} component(s) written in {:.0f} s, {} document(s) open in Fusion.".format(
                    file.name, self.component_count, seconds, self.documents.count))

                # Only record the design as done if it was exported fully and without errors,
                # so that a re-run tries it again otherwise.
                if (self.skip_completed and opened_ok and not self.was_cancelled
                        and self.num_issues == issues_before and self.design_errors == 0):
                    self._mark_completed(file)

        def _write_component(self, component_base_path, component: adsk.fusion.Component):
            if self.progress_dialog and self.progress_dialog.wasCancelled:
                self.was_cancelled = True
                return

            if not self.export_duplicate_components:
                key = self._component_key(component)
                if key in self.exported_components:
                    self.log.info("Component \"{}\" was already exported for this design, skipping.".format(component.name))
                    return
                self.exported_components.add(key)
            self.component_count += 1

            self.log.info("Writing component \"{}\" to \"{}\"".format(component.name, component_base_path))

            output_path = os.path.join(component_base_path, self._cleanup_name(component.name))

            # Export Component
            if 'stp' in self.export_formats:
                try:
                    self._write_step(output_path, component)
                except Exception as e:
                    self.design_errors += 1
                    self.log.error("Error saving STP for {}: {}".format(component.name, e))
            if 'stl' in self.export_formats:
                try:
                    self._write_stl(output_path, component)
                except Exception as e:
                    self.design_errors += 1
                    self.log.error("Error saving STL for {}: {}".format(component.name, e))
            if 'igs' in self.export_formats:
                try:
                    self._write_iges(output_path, component)
                except Exception as e:
                    self.design_errors += 1
                    self.log.error("Error saving IGS for {}: {}".format(component.name, e))

            # Export Sketches
            if self.export_sketches:
                sketches = component.sketches
                if sketches.count > 0:
                    self._create_path(output_path)
                for sketch_index in range(sketches.count):
                    sketch_path = ''
                    try:
                        sketch = sketches.item(sketch_index)
                        sketch_path = os.path.join(output_path, self._cleanup_name(sketch.name))
                        self._write_dxf(sketch_path, sketch)
                    except Exception as e:
                        if sketch_path:
                            self.design_errors += 1
                            self.log.error("Error saving sketch to {}: {}".format(sketch_path, e))
                        else:
                            self.design_errors += 1
                            self.log.error("Error getting sketch from {}: {}".format(component.name, e))

            # Export Bodies
            if self.export_bodies:
                bRepBodies = component.bRepBodies
                meshBodies = component.meshBodies

                if bRepBodies.count > 0:
                    self._create_path(output_path)
                    for index in range(bRepBodies.count):
                        if self.progress_dialog and self.progress_dialog.wasCancelled:
                            self.was_cancelled = True
                            return
                        body = bRepBodies.item(index)
                        self._write_stl_body(os.path.join(output_path, self._cleanup_name(body.name)), body)

                if meshBodies.count > 0:
                    self._create_path(output_path)
                    for index in range(meshBodies.count):
                        if self.progress_dialog and self.progress_dialog.wasCancelled:
                            self.was_cancelled = True
                            return
                        body = meshBodies.item(index)
                        self._write_stl_body(os.path.join(output_path, self._cleanup_name(body.name)), body)

            # Export Subcomponent recursively
            if self.export_subcomponents:
                occurrences = component.occurrences
                subcomponent_count = occurrences.count
                if subcomponent_count > self.max_subcomponent_count:
                    # This is to prevent getting stuck for hours on some PCB design with thousands of components.
                    self.log.info(
                        "Component {} has {} subcomponents, which exceeds the set limit of {}. No subcomponents exported.".format(
                            component.name, subcomponent_count, self.max_subcomponent_count))
                else:
                    for occurrence_index in range(occurrences.count):
                        if self.progress_dialog and self.progress_dialog.wasCancelled:
                            self.was_cancelled = True
                            return
                        sub_component_name = ''
                        try:
                            occurrence = occurrences.item(occurrence_index)
                            sub_component = occurrence.component
                            sub_component_name = sub_component.name
                            sub_path = self._create_path(component_base_path, self._cleanup_name(component.name))

                            self._write_component(sub_path, sub_component)
                        except Exception as e:
                            if sub_component_name:
                                self.design_errors += 1
                                self.log.error("Error saving sub-component {}: {}".format(sub_component_name, e))
                            else:
                                self.design_errors += 1
                                self.log.error("Error getting sub-component from {}: {}".format(component.name, e))

        def _write_step(self, output_path, component: adsk.fusion.Component):
            file_path = output_path + ".stp"
            if not self.overwrite_existing and os.path.exists(file_path):
                self.log.info("Step file \"{}\" already exists".format(file_path))
                return

            self.log.info("Writing step file \"{}\"".format(file_path))
            export_manager = component.parentDesign.exportManager

            options = export_manager.createSTEPExportOptions(output_path, component)
            export_manager.execute(options)

        def _write_stl(self, output_path, component: adsk.fusion.Component):
            file_path = output_path + ".stl"
            if not self.overwrite_existing and os.path.exists(file_path):
                self.log.info("Stl file \"{}\" already exists".format(file_path))
                return

            self.log.info("Writing stl file \"{}\"".format(file_path))
            export_manager = component.parentDesign.exportManager

            try:
                options = export_manager.createSTLExportOptions(component, output_path)
                export_manager.execute(options)
            except BaseException as ex:
                self.log.exception("Failed writing stl file \"{}\"".format(file_path), exc_info=ex)

                if component.occurrences.count + component.bRepBodies.count + component.meshBodies.count > 0:
                    self.num_issues += 1

        def _write_stl_body(self, output_path, body):
            file_path = output_path + ".stl"
            if not self.overwrite_existing and os.path.exists(file_path):
                self.log.info("Stl body file \"{}\" already exists".format(file_path))
                return

            self.log.info("Writing stl body file \"{}\"".format(file_path))
            export_manager = body.parentComponent.parentDesign.exportManager

            try:
                options = export_manager.createSTLExportOptions(body, file_path)
                export_manager.execute(options)
            except BaseException:
                # Probably an empty model, ignore it
                pass

        def _write_iges(self, output_path, component: adsk.fusion.Component):
            file_path = output_path + ".igs"
            if not self.overwrite_existing and os.path.exists(file_path):
                self.log.info("Iges file \"{}\" already exists".format(file_path))
                return

            self.log.info("Writing iges file \"{}\"".format(file_path))

            export_manager = component.parentDesign.exportManager

            options = export_manager.createIGESExportOptions(file_path, component)
            export_manager.execute(options)

        def _write_dxf(self, output_path, sketch: adsk.fusion.Sketch):
            file_path = output_path + ".dxf"
            if not self.overwrite_existing and os.path.exists(file_path):
                self.log.info("DXF sketch file \"{}\" already exists".format(file_path))
                return

            self.log.info("Writing dxf sketch file \"{}\"".format(file_path))

            sketch.saveAsDXF(file_path)

        def _create_path(self, *path):
            out_path = os.path.join(*path)
            os.makedirs(out_path, exist_ok=True)
            return out_path

        def _cleanup_name(self, name):
            # Leading/trailing dots and spaces are stripped: Windows rejects trailing ones,
            # and a name of only dots ("..") would point outside the export folder.
            name = re.sub(r'[^a-zA-Z0-9 \n\.]', ' ', name).strip(' \n.')
            if not name:
                name = "unnamed"  # e.g. a name made only of non-Latin characters

            if name.endswith('.stp') or name.endswith('.stl') or name.endswith('.igs'):
                name = name[0: -4] + "_" + name[-3:]

            return name


    # ------------------------------------------------------------------
    # Project selection dialog
    #
    # The script shows a Fusion command dialog with one checkbox per project
    # in the active hub, plus "Select all" and "Select none" buttons.
    # When the user clicks "Export", the dialog closes and a custom event
    # starts the export, so the long export does not run inside the dialog's
    # own command (where opening and closing documents is unreliable).
    # ------------------------------------------------------------------

    # Event handlers must be kept referenced, or Python garbage-collects them.
    _handlers = []
    _state = {
        "projects": [],          # list of (project_id, project_name) in the active hub
        "checkboxes": [],        # list of (project_id, BoolValueInput) while the dialog is open
        "option_inputs": {},     # option id -> command input while the dialog is open
        "selected_ids": None,    # set of project ids chosen when "Export" was clicked
        "options": None,         # export options chosen when "Export" was clicked
        "custom_event": None,
    }


    def _initially_ticked(project_name):
        if SKIP_PROJECT_NAMES:
            return project_name not in SKIP_PROJECT_NAMES
        if EXPORT_PROJECT_NAMES:
            return project_name in EXPORT_PROJECT_NAMES
        return True


    def _set_all_checkboxes(value):
        for _project_id, checkbox in _state["checkboxes"]:
            checkbox.value = value


    def _show_error(message):
        try:
            adsk.core.Application.get().userInterface.messageBox(message)
        except Exception:
            pass


    def _cleanup():
        # Safe to call more than once.
        app = adsk.core.Application.get()
        try:
            cmd_def = app.userInterface.commandDefinitions.itemById(SELECT_CMD_ID)
            if cmd_def:
                cmd_def.deleteMe()
        except Exception:
            pass
        try:
            if _state["custom_event"] is not None:
                app.unregisterCustomEvent(START_EXPORT_EVENT_ID)
        except Exception:
            pass
        _state["custom_event"] = None
        _state["checkboxes"] = []
        _state["option_inputs"] = {}


    def _finish():
        _cleanup()
        _handlers.clear()
        adsk.terminate()


    class _SelectCommandCreatedHandler(adsk.core.CommandCreatedEventHandler):
        def notify(self, args):
            try:
                cmd = adsk.core.Command.cast(args.command)
                cmd.okButtonText = "Export"
                cmd.setDialogMinimumSize(360, 200)  # width, height in pixels
                inputs = cmd.commandInputs

                hub_name = adsk.core.Application.get().data.activeHub.name
                inputs.addTextBoxCommandInput(
                    "info", "",
                    "Hub: <b>{}</b><br>Choose the options and tick the projects you want to export.".format(
                        html.escape(hub_name)),
                    2, True)

                # --- Options ---
                options_group = inputs.addGroupCommandInput("options_group", "Options")
                options_group.isExpanded = True
                opts = options_group.children
                oi = {}

                oi["open_hidden"] = opts.addBoolValueInput(
                    "opt_open_hidden", "Open documents hidden", True, "", OPEN_DOCUMENTS_HIDDEN)
                oi["open_hidden"].tooltip = "Faster, and Fusion stays in the background, but no screenshots."

                oi["export_screenshot"] = opts.addBoolValueInput(
                    "opt_export_screenshot", "Export screenshots", True, "", EXPORT_SCREENSHOT)
                oi["export_screenshot"].tooltip = "Not available when documents are opened hidden."
                oi["export_screenshot"].isEnabled = not OPEN_DOCUMENTS_HIDDEN

                for fmt, label in SUPPORTED_FORMATS:
                    oi["format_" + fmt] = opts.addBoolValueInput(
                        "opt_format_" + fmt, "Export " + label, True, "", fmt in EXPORT_COMPONENT_FORMATS)
                    oi["format_" + fmt].tooltip = "Export each component as {}.".format(label)

                oi["export_sketches"] = opts.addBoolValueInput(
                    "opt_export_sketches", "Export sketches (.dxf)", True, "", EXPORT_SKETCHES)
                oi["export_bodies"] = opts.addBoolValueInput(
                    "opt_export_bodies", "Export bodies (.stl)", True, "", EXPORT_BODIES)
                oi["export_bodies"].tooltip = "Export each body of each component as its own .stl file."
                oi["export_subcomponents"] = opts.addBoolValueInput(
                    "opt_export_subcomponents", "Export subcomponents", True, "", EXPORT_SUBCOMPONENTS)

                oi["max_subcomponent_count"] = opts.addIntegerSpinnerCommandInput(
                    "opt_max_subcomponent_count", "Max subcomponent count", 0, 100000, 10, MAX_SUBCOMPONENT_COUNT)
                oi["max_subcomponent_count"].tooltip = \
                    "A component with more subcomponents than this has none of them exported."
                oi["max_subcomponent_count"].isEnabled = EXPORT_SUBCOMPONENTS

                oi["skip_completed"] = opts.addBoolValueInput(
                    "opt_skip_completed", "Skip completed designs", True, "", SKIP_COMPLETED_DESIGNS)
                oi["skip_completed"].tooltip = (
                    "Skip designs an earlier run fully exported to the same folder, unless they changed since.")

                oi["skip_stalled"] = opts.addBoolValueInput(
                    "opt_skip_stalled", "Skip designs that stalled before", True, "", SKIP_STALLED_DESIGNS)
                oi["skip_stalled"].tooltip = (
                    "Skip designs on which an earlier run stalled (or Fusion was closed), unless they changed since.")

                _state["option_inputs"] = oi

                # --- Projects ---
                group = inputs.addGroupCommandInput(
                    "projects_group", "Projects ({})".format(len(_state["projects"])))
                group.isExpanded = True

                select_all = group.children.addBoolValueInput("select_all", "", False, "", False)
                select_all.text = "Select all"
                select_none = group.children.addBoolValueInput("select_none", "", False, "", False)
                select_none.text = "Select none"

                _state["checkboxes"] = []
                for index, (project_id, project_name) in enumerate(_state["projects"]):
                    checkbox = group.children.addBoolValueInput(
                        "project_{}".format(index), project_name, True, "", _initially_ticked(project_name))
                    _state["checkboxes"].append((project_id, checkbox))

                on_input_changed = _SelectInputChangedHandler()
                cmd.inputChanged.add(on_input_changed)
                _handlers.append(on_input_changed)

                on_validate = _SelectValidateHandler()
                cmd.validateInputs.add(on_validate)
                _handlers.append(on_validate)

                on_execute = _SelectExecuteHandler()
                cmd.execute.add(on_execute)
                _handlers.append(on_execute)

                on_destroy = _SelectDestroyHandler()
                cmd.destroy.add(on_destroy)
                _handlers.append(on_destroy)
            except Exception:
                _show_error("Failed to create project selection dialog:\n{}".format(traceback.format_exc()))


    class _SelectInputChangedHandler(adsk.core.InputChangedEventHandler):
        def notify(self, args):
            try:
                changed_id = args.input.id
                oi = _state["option_inputs"]
                if changed_id == "select_all":
                    _set_all_checkboxes(True)
                elif changed_id == "select_none":
                    _set_all_checkboxes(False)
                elif changed_id == "opt_open_hidden":
                    # Screenshots need a visible document.
                    oi["export_screenshot"].isEnabled = not oi["open_hidden"].value
                elif changed_id == "opt_export_subcomponents":
                    oi["max_subcomponent_count"].isEnabled = oi["export_subcomponents"].value
            except Exception:
                _show_error("Failed:\n{}".format(traceback.format_exc()))


    class _SelectValidateHandler(adsk.core.ValidateInputsEventHandler):
        def notify(self, args):
            # "Export" is only enabled while at least one project is ticked.
            try:
                args.areInputsValid = any(checkbox.value for _pid, checkbox in _state["checkboxes"])
            except Exception:
                args.areInputsValid = False


    class _SelectExecuteHandler(adsk.core.CommandEventHandler):
        def notify(self, args):
            try:
                oi = _state["option_inputs"]
                options = {
                    "open_hidden": oi["open_hidden"].value,
                    "export_screenshot": oi["export_screenshot"].value and not oi["open_hidden"].value,
                    "export_formats": [fmt for fmt, _label in SUPPORTED_FORMATS if oi["format_" + fmt].value],
                    "export_sketches": oi["export_sketches"].value,
                    "export_bodies": oi["export_bodies"].value,
                    "export_subcomponents": oi["export_subcomponents"].value,
                    "max_subcomponent_count": max(0, int(oi["max_subcomponent_count"].value)),
                    "skip_completed": oi["skip_completed"].value,
                    "skip_stalled": oi["skip_stalled"].value,
                }
                selected_ids = set(
                    project_id for project_id, checkbox in _state["checkboxes"] if checkbox.value)
                _state["options"] = options
                _state["selected_ids"] = selected_ids
            except Exception:
                # If the choices can't be read, export nothing rather than guess.
                _state["selected_ids"] = None
                _state["options"] = None
                _show_error("Failed to read the selected projects and options:\n{}".format(traceback.format_exc()))


    class _SelectDestroyHandler(adsk.core.CommandEventHandler):
        def notify(self, args):
            # Runs when the dialog closes, whether by "Export" or "Cancel".
            _state["checkboxes"] = []
            _state["option_inputs"] = {}
            if _state["selected_ids"] and _state["options"] is not None:
                adsk.core.Application.get().fireCustomEvent(START_EXPORT_EVENT_ID)
            else:
                _finish()


    class _StartExportHandler(adsk.core.CustomEventHandler):
        def notify(self, args):
            app = adsk.core.Application.get()
            try:
                selected_ids = _state["selected_ids"]
                options = _state["options"]
                _state["selected_ids"] = None
                _state["options"] = None
                if options is None:
                    _show_error("The export options could not be read, so nothing was exported.")
                    return
                with Fusion360HubExporter(app, options) as total_export:
                    total_export.run(selected_ids)
            except Exception:
                _show_error("Failed:\n{}".format(traceback.format_exc()))
            finally:
                _finish()


    def run(context):
        try:
            app = adsk.core.Application.get()
            ui = app.userInterface

            hub = app.data.activeHub
            if hub is None:
                ui.messageBox("No active hub. Please select a hub in Fusion and try again.")
                return

            all_projects = hub.dataProjects
            _state["projects"] = [
                (all_projects.item(i).id, all_projects.item(i).name) for i in range(all_projects.count)
            ]
            _state["selected_ids"] = None
            _state["options"] = None
            if not _state["projects"]:
                ui.messageBox("The active hub \"{}\" has no projects to export.".format(hub.name))
                return

            _cleanup()  # remove leftovers from an earlier run that did not finish cleanly

            custom_event = app.registerCustomEvent(START_EXPORT_EVENT_ID)
            _state["custom_event"] = custom_event
            on_start_export = _StartExportHandler()
            custom_event.add(on_start_export)
            _handlers.append(on_start_export)

            cmd_def = ui.commandDefinitions.addButtonDefinition(
                SELECT_CMD_ID, "Fusion 360 Hub Exporter", "Select the projects to export")
            on_created = _SelectCommandCreatedHandler()
            cmd_def.commandCreated.add(on_created)
            _handlers.append(on_created)

            cmd_def.execute()

            # Keep the script alive while the dialog is open; _finish() ends it.
            adsk.autoTerminate(False)

        except Exception:
            _show_error("Failed:\n{}".format(traceback.format_exc()))
            _cleanup()
            _handlers.clear()


    def stop(context):
        _cleanup()
        _handlers.clear()


except Exception as e:
    file_folder = os.path.dirname((os.path.realpath(__file__)))
    file_handler = FileHandler(os.path.join(file_folder, 'error.log'))
    file_handler.setFormatter(Formatter('%(asctime)s - %(levelname)s - %(message)s'))
    errorlog = Logger(LOGGER_NAME)
    errorlog.addHandler(file_handler)
    errorlog.error("Error in Fusion360HubExporter: {}".format(e))
    exit(1)
