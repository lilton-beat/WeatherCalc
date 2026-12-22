# WeatherCalc

A Microsoft Project add-in that quantifies weather-related delays across a marine construction schedule and generates detailed statistical impact reports.

## 📋 Overview

WeatherCalc is a .NET Framework 4.7.2 add-in for Microsoft Project. It integrates with Project through a custom ribbon interface, calculates how weather affects task durations and generates a report containing statistical results.

Task calendars are assembled with working times based on historical environmental conditions. This is done by calling external code, maintained in separate repositories:

- **WeatherEngine.exe**
  - Compiles Microsoft Project calendars as .XML files
  - Uses ERA5 climate model hourly time series data (1950 to 2022), downloaded from [OpenMeteo.com](https://open-meteo.com). OpenMeteo data is subject to volume and licensing restrictions; please refer to their website.
  - Requires, as input, a logical expression defining the limiting environmental conditions for each calendar, such as `WindS <= 30`. Expressions follow the syntax of (and are parsed and evaluated by) the C++ mathematical parsing library [ExprTk](https://github.com/ArashPartow/exprtk).

- **ExpressionBuilder.exe**
  - Creates and tests more complex expressions, defined as functions, using ExprTk. For example:
    - `RAO_VesselX(WaveH, WaveP)` comparing the current significant wave height against a limiting condition defined by wave period, for a specific vessel.
    - `VesselY_AnchorPatternB(WindS, WindD, WaveH)` defining limiting conditions for a vessel working within an anchor pattern, where "drive-on" conditions may be important.
  - Functions are pre-compiled for use in WeatherEngine.

## ✨ Key Features

- **Weather impact quantification**: Analyzes how weather affects task completion by simulating the project across multiple years and date ranges.
- **Statistical analysis**:
  - Mean, maximum and minimum delay calculations
  - Percentile-based delay distribution (E0 through E100)
  - Individual task impact analysis
- **PDF report generation**: Reports with histograms, statistics tables and project data
- **Flexible analysis ranges**: All ranges use 71 years of hindcast model data. Although the calendars cover 1950 to 2022, only 71 of those years are used so that the schedule cannot overrun into the unweathered period at the end of the calendars.
  - **Point**: same start date, all years
  - **10-day range**: a window around the start date, all years
  - **Monthly range**: the full calendar month containing the start date, all years
- **Calendar-based task management**: Supports multi-calendar projects with custom calendar assignments.
- **Weather window integration**: Automatic schedule management for tasks that must be completed within a weather window, rather than being split.
- **Geographic location support**: Analysis based on specific coordinates (Northing/Easting).
- **Task Range Option**: Optionally allows the user to select a particular subset of tasks to compile statistics for.

## 🏗️ Architecture

| Component | Purpose |
|-----------|---------|
| `ThisAddIn.cs` | VSTO add-in lifecycle management, project event handlers and gate task (weather window) reconciliation |
| `WeatherNavigator.cs` | Ribbon UI with buttons for calendar generation (via WeatherEngine), report generation, function generation (via ExpressionBuilder), data visualization and a user guide. |
| `WeatherImpactReportGenerator.cs` | PDF document creation and formatting using PDFSharp; handles report layout and styling |
| `ImpactReportCompiler.cs` | Core analysis engine; iterates through sample start dates, calculates delays and manages the compilation workflow |
| `DelayRecords.cs` | Task delay tracking and recording; maintains extended task and gate task statistics |
| `TimeStats.cs` | Statistical calculations |
| `AnalysisRangeForm.cs` | Form for selecting the analysis date range (point, window or monthly) and optionally task range |
| `DownloadForm.cs` | Project data input form (calendar set name, coordinates, calendar expressions) |
| `ChartChooserForm.cs` | Date range selector for visualizing wave and wind data |
| `WorkingForm.cs` | Progress indicator during analysis execution |

## 🛠️ Technologies

- **Language**: C# (.NET Framework 4.7.2)
- **Office integration**: Microsoft Office Interop (MSProject)
- **PDF generation**: [PDFSharp](https://www.pdfsharp.net) (AGPL License)
- **UI framework**: Windows Forms + Office Ribbon SDK
- **Charting**: [ScottPlot](https://scottplot.net) (MIT License) for wave and wind visualizations
- **Statistics**: Custom distribution implementation
- **Logging**: File-based asynchronous logging

## 📦 Requirements

- **OS**: Windows
- **Microsoft Project**: 2016 or later
- **.NET Framework**: 4.7.2 or higher

## 🚀 Installation & Setup

### Development prerequisites

- Visual Studio 2022
- .NET Framework 4.7.2 SDK
- Microsoft Office Developer Tools (for VSTO support)
- NuGet (for dependency management)

### Steps

1. **Clone the repository**

```bash
   git clone https://github.com/lilton-beat/WeatherCalc.git
```

2. **Build the solution**
   - Open the solution in Visual Studio 2022.
   - Restore the NuGet packages.
   - Build the solution (x86/x64 as needed).

3. **Deploy the add-in**
   - The build creates a deployment package.
   - Follow Microsoft Project's add-in installation procedure.
   - Enable the add-in in Project's settings.

4. **Configure paths**
   - Ensure the directory `C:\WeatherFiles\WeatherNavigator\` exists.
   - Place `ProjectData.txt` and `ParamList.txt` in that directory.
   - Logs are written to `C:\VSLogs\`.

## 📖 Usage

1. **Open a project** in Microsoft Project.
2. **Open the WeatherCalc ribbon menu.** The custom ribbon appears after the add-in loads.
3. **Enter the project details** using the Download Form button:
   - Calendar set name
   - Geographic site coordinates (Northing/Easting)
   - Calendar limiting conditions (one line per calendar; use ExpressionBuilder for expressions requiring more lines)
4. **Generate the calendars** (via WeatherEngine).
5. **Select the analysis type:**
   - **Point**: single-day analysis
   - **10-day range**: -4/+5 date range around the start date
   - **Month**: all days in the month containing the start date
 
 ## 📄 License

Copyright 2026 Derek Birnie

WeatherCalc is licensed under the [Apache License 2.0](LICENSE).

