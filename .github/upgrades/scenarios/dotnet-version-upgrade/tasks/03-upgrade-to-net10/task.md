# 03-upgrade-to-net10: Upgrade to net10.0-windows

With the project in SDK-style format, apply the full framework upgrade to `net10.0-windows` and update the Excel-DNA package to its modern 1.8+ equivalent.

Key changes:
- Change `<TargetFramework>` from `net48` to `net10.0-windows`
- Replace `Excel-DNA 0.32` / `Excel-DNA.Lib 0.32` (old package IDs) with `ExcelDna.AddIn` and `ExcelDna.Integration` at version 1.8+
- Update the `FlowChartDNA-AddIn.dna` file format if required by Excel-DNA 1.8+ (the DNA file schema changed in newer versions)
- Resolve any compilation errors introduced by the TFM change (API surface differences between net48 and net10.0-windows)
- Ensure the WPF UI components (FlowChartBuilder, NewElementDialogue) compile cleanly on net10.0-windows

The Office interop APIs used (`MsoAutoShapeType`, `Excel.Application`, `Excel.Worksheet`, `Excel.Shape`) are expected to be compatible — verify during build.

**Done when**: Project builds successfully targeting net10.0-windows with 0 errors and 0 warnings; Excel-DNA updated to 1.8+; all source files compile.
