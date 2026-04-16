# FlowChartDNA

FlowChartDNA is an Excel add-in built with Excel-DNA and WPF. It provides a simple flowchart builder UI and logic for analyzing connector chains between Excel flowchart shapes.

## What this project does

- Adds a custom Excel command: `FlowChartDNA -> Flow chart builder`
- Opens a WPF window where users can add common flowchart shapes to the active worksheet
- Tracks flowchart elements and connector relationships
- Builds logical connector chains and maps them to `FlowChartElement` and `FlowChartConnector` objects

## Tech stack

- C#
- .NET Framework `net48`
- Excel-DNA (`Excel-DNA`, `Excel-DNA.Lib`)
- Microsoft Office COM Interop (`Microsoft.Office.Core`, `Microsoft.Office.Interop.Excel`)
- WPF

## Project layout

- `FlowChartDNA.sln`: Solution file
- `FlowChartDNA/FlowChartDNA.csproj`: Main add-in project
- `FlowChartDNA/FlowChartDNA-AddIn.dna`: Excel-DNA add-in definition
- `FlowChartDNA/Loader.cs`: Excel command entry point for launching the builder window
- `FlowChartDNA/FlowChartBuilder/`: WPF UI
  - `FlowChartBuilder.xaml` + `.xaml.cs`: Main flowchart builder window
  - `NewElementDialogue.xaml` + `.xaml.cs`: Additional dialog UI
- `FlowChartDNA/FlowchartComponents/`: Core domain model and graph logic
  - `FlowChart.cs`: Flowchart aggregate and build orchestration
  - `FlowChartElement.cs`: Individual flowchart node/shape wrapper
  - `FlowChartConnector.cs`: Connector chain wrapper between elements
  - `ExcelConnector.cs`: Thin wrapper around Excel connector shapes
  - `ExcelConnectorList.cs`: Connector traversal and connectivity utilities
  - `Enums.cs`: Shared enums and helper utilities

## Prerequisites

- Windows
- Microsoft Excel (desktop)
- Visual Studio 2022 with .NET desktop development workload
- .NET Framework 4.8 targeting pack/developer pack

## Build and run

### Build from Visual Studio

1. Open `FlowChartDNA.sln`
2. Build the solution in `Debug` or `Release`

### Build from command line (recommended for this repo)

Use full MSBuild (not `dotnet build`, because COM reference resolution requires desktop MSBuild):

```powershell
"C:\Program Files\Microsoft Visual Studio\18\Professional\MSBuild\Current\Bin\MSBuild.exe" FlowChartDNA.sln /p:Configuration=Debug /t:Rebuild
```

## Loading the add-in in Excel

The build output contains Excel-DNA `.xll` files and `.dna` metadata in the project output folders (for example under `FlowChartDNA/bin/Debug`).

Typical local testing flow:

1. Build the solution
2. Open the generated `.xll` file in Excel
3. In Excel, use the command `FlowChartDNA -> Flow chart builder`

## Current behavior notes

- The builder window currently places new shapes at default coordinates with default dimensions
- Right-click handling in the sheet is wired but currently only reserves behavior for future context-menu work
- Some formatting/coloring logic in connector/element classes is scaffolded for future implementation

## Troubleshooting

- If `dotnet build` fails with `ResolveComReference` errors, use full MSBuild from Visual Studio as shown above
- If Excel does not show the command menu, confirm the `.xll` loaded successfully and that `FlowChartDNA.dll` is present beside the `.dna`/`.xll`

## License

No license file is currently included in this repository.
