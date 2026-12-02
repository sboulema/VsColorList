# VsColorList

Visual Studio extension that exports colors from all installed Visual Studio themes to Excel and JSON.

## Supported Visual Studio versions

- Visual Studio 2022 17.14
- Visual Studio 2026 18.12

The project uses the multi-targeted VisualStudio.Extensibility SDK and runs in-process because retrieving all themes requires the Visual Studio color theme service.

## Usage

Run **Extensions > Export Visual Studio Theme Colors**.

The extension writes an Excel workbook and a JSON file to the system temporary directory.