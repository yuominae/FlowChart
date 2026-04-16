# Upgrade Options — FlowChartDNA

Assessment: 1 project (FlowChartDNA), net48 → net10.0-windows, legacy csproj format, Excel-DNA 0.32 (major version update required), COM interop references

---

## Strategy

### Upgrade Strategy

| Value | Description |
|-------|-------------|
| **All-at-Once** (selected) | Single project — no dependency graph to manage. All changes applied in one atomic pass. Fixed by .NET Framework single-project rule. |

*Note: This selection is fixed for single-project .NET Framework solutions — it cannot be changed.*

---

## Project Structure

### Project Approach

| Value | Description |
|-------|-------------|
| **In-place** (selected) | FlowChartDNA is a class library (Excel add-in) with no dependents remaining on .NET Framework. TFM is replaced directly. |
| Multi-targeting | Not applicable — no downstream consumers that need to stay on .NET Framework |

---

## Modernization

### Nullable Reference Types

| Value | Description |
|-------|-------------|
| **Leave Disabled** (selected) | The Excel-DNA major version upgrade is already a high-risk migration. Enabling nullable simultaneously would create a large volume of warnings. Enable separately after migration stabilises. |
| Enable | Not recommended — assessment shows high-risk breaking changes from Excel-DNA 0.32 → 1.8+ |

---

**To proceed:** Reply `confirm` or `start`  
**To change:** Move `(selected)` to a different row and tell me what to adjust
