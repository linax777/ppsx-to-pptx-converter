# ppsx-to-pptx-converter

Language: English | [繁體中文](README.zh-TW.md)

A Windows desktop tool that converts `.ppsx` files into editable `.pptx` files through Microsoft PowerPoint automation.

## What this tool does

- Converts a single `.ppsx` file or all `.ppsx` files in one folder level.
- Supports output to the same folder or a custom output folder.
- Skips conversion if the target `.pptx` already exists.
- Supports drag-and-drop for one `.ppsx` file or one folder.

## Requirements

- Windows desktop environment
- Microsoft PowerPoint installed

## Run the EXE

Download `ppsx-to-pptx-converter.exe` file from the [latest release](https://github.com/yourname/yourrepo/releases/latest) and run it directly. No installation required.

## How to use

1. Choose a source:
   - one `.ppsx` file, or
   - one folder (non-recursive scan).
2. Choose output mode:
   - same folder as source, or
   - custom output folder.
3. Click `Start Conversion`.
4. Review summary and detailed results in the GUI.

## Notes and cautions

- Folder mode scans only the selected folder (no subfolders).
- Non-`.ppsx` files in folder mode are ignored.
- Existing `.pptx` files are skipped (not overwritten).
- The app requires PowerPoint COM automation and is Windows-only.

## Troubleshooting

- **PowerPoint is not installed**
  - Symptom: conversion fails immediately with a startup or COM-related message.
  - Fix: install Microsoft PowerPoint and launch it once, then try again.

- **Source file is locked or in use**
  - Symptom: specific file conversion fails while others may continue.
  - Fix: close the file in PowerPoint or other apps, then rerun conversion.

- **Output file already exists**
  - Symptom: result shows skipped entries.
  - Fix: this is expected behavior; delete or rename the existing `.pptx` and rerun if replacement is needed.

- **Permission denied for target folder**
  - Symptom: conversion fails when writing output.
  - Fix: choose a writable folder (for example under your user Documents) or run with proper permissions.
