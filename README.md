# SolidWorks Underbody Geometry Extractor

SolidWorks VBA macro that pulls geometry data off the FSAE underbody (undertray) sketches and writes it to text files. The text files feed an Excel underbody solver that uses a modified Bernoulli equation with friction losses to estimate downforce and center of pressure.

## What it does

You select three things in the FeatureManager tree, Ctrl+click, in this order:

1. Inboard Sweep Guide (sketch)
2. Inboard Strake Profile (sketch, a reference plane, or a flat face). This is used as the inlet reference plane.
3. Vertical Control Plane (sketch). Its sketch plane is used as the mid-plane.

Then run the macro (Tools > Macro > Run).

It samples the sweep guide and works out, for each point, the distance from the inlet and the distance from the mid-plane. It samples the vertical control plane densely (1000 points per segment) to get a height profile, then uses linear interpolation to get the height at each guide point. The segments are chained together by matching end points, construction geometry is skipped, and the rows are sorted from the inlet back. Height is set to 0 at the last row (furthest from the inlet).

Output goes to `C:\Temp` (change `OUT_DIR` at the top of the code), in mm, 6 decimals, nearest to the inlet first:

| File | Columns |
|---|---|
| `<guide name>.txt` | Dist_from_inlet_mm, Dist_from_midplane_mm |
| `<VCP name>.txt` | Dist_from_inlet_mm, Height_mm |
| `Underbody_combined.txt` | Dist_from_inlet_mm, Dist_from_midplane_mm, Height_mm |

The main version writes 250 rows, so the combined file has 250 x 3 = 750 values.

Settings at the top of the code:

- `N_ROWS`: total rows in each file (default 250)
- `N_DENSE`: samples per segment on the vertical control plane, only used for interpolation (default 1000)
- `VERT_AXIS`: which model axis is vertical, 0 = X, 1 = Y, 2 = Z
- `UP_SIGN`: 1 if that axis points up, -1 if down
- `JOIN_TOL`: max gap between segment ends that still counts as connected
- `OUT_DIR`: output folder

## Files

- `UnderbodyGeometryExtractor.swp`: the macro file to open in SolidWorks. It has two modules.
- `src/UnderbodyGeometryExtractor.bas`: source of the main module (250 rows / 750 values), readable here on GitHub.
- `src/UnderbodyExport_v3_fixed_per_segment.bas`: source of the other module, an earlier version that takes 50 points per segment instead of a fixed 250 rows total.

The `.bas` files were extracted from the `.swp` so the code can be read without SolidWorks. To use the macro, download the `.swp` and run it in SolidWorks.

Tested with SolidWorks 2026.
