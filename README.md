# VU Student Reporting V4

This `v4` branch holds the standalone **VU Student Reporting V4** desktop app: .NET 8 WinForms (C#), connecting to the `ElectrotechnologyHUB` SQL Server database.

The `master` branch remains live production **V3.2**. Do not merge V4 into `master` or `release` until a V4 release is intended.

## Layout

- `VUSR.V4.sln` — solution
- `src/VUSR.V4.Core` — shared logic (`net8.0`)
- `src/VUSR.V4.App` — WinForms UI (`net8.0-windows`)
- `tests/VUSR.V4.Tests` — unit tests
- `packaging/` — MSI packaging
- `tools/` — icon, user-guide, and helper scripts
- `WHATSNEW.txt` — V4 change notes
- `VU-Student-Reporting-V4-User-Guide.pdf` — user guide

## Build and test

```bash
dotnet test -c Release
```

The WinForms app targets Windows. Core and tests target `net8.0`.
