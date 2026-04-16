# Upgrade Assessment: FlowChartDNA → net10.0-windows

**Generated**: 2026-04-16  
**Source**: .NET Framework 4.8 (legacy non-SDK csproj)  
**Target**: net10.0-windows  

---

## Executive Summary

| Item | Value |
|------|-------|
| Projects | 1 (FlowChartDNA) |
| Source framework | net48 (legacy project format) |
| Target framework | net10.0-windows |
| Risk level | **High** |
| Source files | 9 .cs files + 2 XAML files |
| Primary blocker | Legacy csproj format must be converted to SDK-style before upgrade |

---

## Project: FlowChartDNA

### Current State

- **Project format**: Legacy (`ToolsVersion="12.0"`) — Visual Studio 2013 era
- **Target framework**: `v4.8`
- **Package manager**: `packages.config` (old-style)
- **Dependencies**:
  - `Excel-DNA 0.32` (2013-era; current is 1.8+) — referenced as local DLL from `packages/` folder
  - `ExcelDna.Integration 0.32` — same
  - WPF (PresentationCore, PresentationFramework, WindowsBase, System.Xaml)
  - COM References: `Microsoft.Office.Core`, `Microsoft.Office.Interop.Excel`, `VBIDE`

### Required Changes

#### 1. Convert to SDK-Style Project (BLOCKER)
The automated assessment tool cannot process legacy csproj format. The project must be converted to SDK-style before the .NET 10 upgrade.

- Replace `<Project ToolsVersion="12.0" xmlns="...">` with `<Project Sdk="Microsoft.NET.Sdk">`
- Remove redundant `<Reference>` entries (auto-included in SDK-style)
- Remove `packages.config`; switch to `<PackageReference>` items
- Remove legacy `<Import>` of `Microsoft.CSharp.targets`
- Set `<UseWPF>true</UseWPF>` for WPF support
- Set `<TargetFramework>net10.0-windows</TargetFramework>`
- Remove `Properties/AssemblyInfo.cs` content (auto-generated in SDK-style)

#### 2. Update Excel-DNA (HIGH RISK)
`Excel-DNA 0.32` is ~12 years old. The current version is `1.8.x`. There are many breaking changes between 0.32 and 1.8:

- Package ID changed: `Excel-DNA` → `ExcelDna.AddIn`, `Excel-DNA.Lib` → `ExcelDna.Integration`
- The `.dna` file format has been updated
- Build process for `.xll` changed — now uses `ExcelDna.PackXll` (replaces old xcopy PostBuildEvent)
- `ExcelDnaUtil.Application` API is unchanged

#### 3. Replace COM References with NuGet (MEDIUM RISK)
COM references (`Microsoft.Office.Interop.Excel`, `Microsoft.Office.Core`, `VBIDE`) cannot be used in SDK-style projects directly. Must use NuGet packages:

- `Microsoft.Office.Interop.Excel` (NuGet) — wraps the COM interop types
- `Microsoft.Vbe.Interop` (NuGet, if needed) — for VBIDE
- Alternatively: `<EmbedInteropTypes>true</EmbedInteropTypes>` with a `<COMReference>` is still supported in SDK-style with `<UseWindowsForms>` or `<UseWPF>` but is less reliable

#### 4. Remove Hardcoded PostBuildEvent (LOW RISK)
The PostBuildEvent contains hardcoded paths to `C:\Users\RISE123\...` (original developer's machine). These must be removed. Excel-DNA 1.8+ handles `.xll` packaging automatically via MSBuild.

#### 5. Fix .dna File Reference
The `FlowChartDNA-AddIn.dna` file references the assembly. Its format and required content may need updating for Excel-DNA 1.8+.

#### 6. Source Code Compatibility
The source code itself uses standard WPF and Office interop APIs that are compatible with .NET 10. No major code-level breaking changes are expected.

- `ExcelDna.Integration` API (`[ExcelCommand]`, `ExcelDnaUtil.Application`) is preserved in modern Excel-DNA
- WPF APIs used are all compatible with net10.0-windows
- `Microsoft.Office.Core.MsoAutoShapeType` enum values are unchanged

---

## Risk Summary

| Risk | Severity | Mitigation |
|------|----------|------------|
| Legacy csproj format | HIGH | Must convert to SDK-style first |
| Excel-DNA 0.32 → 1.8 breaking changes | HIGH | Update packages, .dna file, remove old xcopy build steps |
| COM references | MEDIUM | Replace with NuGet interop packages |
| Hardcoded PostBuildEvent paths | LOW | Remove entirely (Excel-DNA 1.8 handles this automatically) |
| Source code compatibility | LOW | No significant API changes |

---

## Package Analysis

| Package (current) | Version | Status | Action |
|-------------------|---------|--------|--------|
| Excel-DNA | 0.32.0 | ⚠️ Very outdated | Replace with `ExcelDna.AddIn` 1.8+ |
| Excel-DNA.Lib | 0.32.0 | ⚠️ Very outdated | Replace with `ExcelDna.Integration` 1.8+ |

No security vulnerabilities found for these packages (they are not listed in NVD; they are old but not known-vulnerable).

---

## Upgrade Strategy

**Two-phase approach** (required due to legacy project format):

1. **Convert to SDK-style** + set TFM to `net10.0-windows` — single combined step since we're doing a full upgrade
2. **Update Excel-DNA** to 1.8+ and fix build artifacts
3. **Validate build** and fix any remaining issues
