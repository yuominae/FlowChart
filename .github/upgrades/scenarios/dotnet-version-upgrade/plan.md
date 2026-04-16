# .NET Version Upgrade Plan — FlowChartDNA

## Overview

**Target**: Modernize FlowChartDNA to SDK-style project format (keeping net48 target framework)  
**Scope**: 1 project (~9 source files, ~500 LOC), legacy csproj format converted to SDK-style, WPF + Excel-DNA 0.32

### Selected Strategy
**All-at-Once** — single project, no dependency graph to manage. All changes applied in one atomic pass.  
**Rationale**: 1 project, straightforward dependency structure. .NET Framework single-project rule applies.

### Framework Decision
**Target Framework**: net48 (no runtime version change)  
**Rationale**: Excel add-ins with COM interop and Excel-DNA 0.32 have limited .NET Core support. SDK-style project format modernizes the structure while keeping a proven, reliable runtime. Future framework upgrades (net6/8) can be explored separately if needed.

---

## Tasks

### 01-prerequisites: Verify SDK and Toolchain

Confirm that the .NET 10 SDK is installed and available on this machine, and that the solution is in a clean state for upgrade. Check for any global.json that might pin an older SDK version.

**Done when**: .NET 10 SDK confirmed installed; no global.json conflicts; working branch is clean.

---

### 02-sdk-style-conversion: Convert to SDK-Style Project Format

Convert `FlowChartDNA.csproj` from legacy ToolsVersion=12.0 format to modern SDK-style format while keeping the current .NET Framework 4.8 target framework unchanged. This is a structural-only change — no TFM or package version changes.

The conversion covers:
- Replace the legacy `<Project ToolsVersion="12.0" xmlns="...">` root with `<Project Sdk="Microsoft.NET.Sdk">`
- Add `<UseWPF>true</UseWPF>` for WPF support
- Remove the explicit `<Import Project="$(MSBuildToolsPath)\Microsoft.CSharp.targets" />` (SDK provides this)
- Remove redundant `<Reference>` framework assembly entries (System, System.Core, etc.) that SDK-style auto-includes
- Remove the `packages.config` file; replace with `<PackageReference>` items pointing to the same Excel-DNA 0.32 packages
- Remove `Properties/AssemblyInfo.cs` attributes that conflict with SDK auto-generation (AssemblyVersion, AssemblyTitle, etc.)
- Keep `<TargetFrameworkVersion>v4.8</TargetFrameworkVersion>` (or `<TargetFramework>net48</TargetFramework>` in SDK style) — no TFM change
- Remove the hardcoded `<PostBuildEvent>` referencing `C:\Users\RISE123\...`
- Handle COM references: update to use COMReference items compatible with SDK-style projects (no external Office SDK needed)

The project must build successfully against net48 after this task.

**Done when**: Project builds successfully targeting net48 in SDK-style format; packages.config removed; COM reference errors resolved; PostBuildEvent removed.

---

### 03-finalize-packages: Verify Excel-DNA and Dependencies

Confirm that Excel-DNA 0.32 and its dependencies are correctly configured and that all NuGet packages restore properly. Verify the `.dna` file is present and correctly referenced.

**Done when**: All packages restore without errors; Excel-DNA 0.32 is available; .dna file is present and configured; build succeeds.

---

### 04-final-validation: Validate and Document

Run a final full build to confirm everything is clean. Verify build artifacts are present. Document any deferred recommendations (e.g., nullable reference types, future framework upgrades).

**Done when**: Solution builds clean (0 errors, 0 warnings); build succeeds; any deferred items are documented.
