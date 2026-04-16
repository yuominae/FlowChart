# 02-sdk-style-conversion: Convert to SDK-Style Project Format

Convert `FlowChartDNA.csproj` from legacy ToolsVersion=12.0 format to modern SDK-style format while keeping the current .NET Framework 4.8 target framework unchanged. This is a structural-only change — no TFM or package version changes.

The conversion covers:
- Replace the legacy `<Project ToolsVersion="12.0" xmlns="...">` root with `<Project Sdk="Microsoft.NET.Sdk">`
- Add `<UseWPF>true</UseWPF>` for WPF support
- Remove the explicit `<Import Project="$(MSBuildToolsPath)\Microsoft.CSharp.targets" />` (SDK provides this)
- Remove redundant `<Reference>` framework assembly entries (System, System.Core, etc.) that SDK-style auto-includes
- Remove the `packages.config` file; replace with `<PackageReference>` items pointing to the same Excel-DNA 0.32 packages
- Remove `Properties/AssemblyInfo.cs` attributes that conflict with SDK auto-generation (AssemblyVersion, AssemblyTitle, etc.)
- Keep `<TargetFrameworkVersion>v4.8</TargetFrameworkVersion>` (or `<TargetFramework>net48</TargetFramework>` in SDK style) — no TFM change yet
- Remove the hardcoded `<PostBuildEvent>` referencing `C:\Users\RISE123\...`
- Handle COM references: migrate `<COMReference>` items to NuGet-based Office interop packages (`Microsoft.Office.Interop.Excel`, `Microsoft.Office.Core`)

The project must build successfully against net48 after this task before proceeding.

**Done when**: Project builds successfully targeting net48 in SDK-style format; packages.config removed; no COM reference errors; PostBuildEvent removed.
