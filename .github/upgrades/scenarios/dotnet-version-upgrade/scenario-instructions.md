# .NET Version Upgrade — FlowChartDNA

## Preferences

- **Flow Mode**: Automatic
- **Target Framework**: net48 (SDK-style)
- **Strategy**: All-at-Once
- **Commit Strategy**: Single Commit at End

## Source Control

- **Source branch**: main
- **Working branch**: upgrade-to-NET10 (already active)
- **Pending changes**: None

## Upgrade Options

- **Strategy**: All-at-Once (fixed — single .NET Framework project)
- **Project Approach**: In-place (no remaining Framework consumers)
- **Nullable Reference Types**: Leave Disabled (enable separately after migration stabilises — user confirmed)

## Decisions

- **Framework Target Change**: Pivoted from net10.0-windows to net48 (SDK-style). Reason: Excel add-ins with COM interop have limited .NET Core support; Excel-DNA 0.32 is proven on net48. SDK-style conversion modernizes the project format without changing the runtime. User can upgrade to net6/8 in a future phase if needed.
