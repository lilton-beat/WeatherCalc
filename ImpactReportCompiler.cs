// Copyright 2026 Derek Birnie
//
// Licensed under the Apache License, Version 2.0 (the "License");
// you may not use this file except in compliance with the License.
// You may obtain a copy of the License at
//
//     http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing, software
// distributed under the License is distributed on an "AS IS" BASIS,
// WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
// See the License for the specific language governing permissions and
// limitations under the License.

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using MSP = Microsoft.Office.Interop.MSProject;

namespace WeatherCalc
{
    internal class ImpactReportCompiler
    {
        //private string startTaskName;
        //private string endTaskName;
        //private DateTime startTaskStart;
        //private DateTime endTaskEnd;

        private string startRangeTaskName;
        private string endRangeTaskName;
        private DateTime startRangeTaskStart;
        private DateTime endRangeTaskEnd;

        private DateTime newCleanStart;
        private DateTime newCleanFinish;
        private DateTime newCleanRangeStart;
        private DateTime newCleanRangeFinish;
        private double newCleanRangeDuration;

        private double newCleanDuration;
        private bool _processingGates = false;

        private int sampleSize;

        public void Compile(MSP.Application projectApp, MSP.Project currentProject, string ref_fileN, string ref_Northing, string ref_Easting, int rangeSelector, MSP.Task startTask, MSP.Task finishTask, bool generateRangeReport)
        {
            try
            {
                // trim the file name to just the name with no extension or path
                string projectName = Path.GetFileNameWithoutExtension(currentProject.FullName);
                string outputDirectory = Path.Combine(@"C:\WeatherFiles\WeatherNavigator\Output Reports");

                // Set up to compile lists of delayed tasks - whole project
                DelayRecords fullDelayRecords = new DelayRecords();
                fullDelayRecords.SetUpFullDelayLists(currentProject);

                // Set up to compile lists of delayed tasks - chosen task range
                DelayRecords rangeDelayRecords = new DelayRecords();
                if (generateRangeReport)
                {
                    rangeDelayRecords.SetUpRangeDelayLists(currentProject, startTask, finishTask);
                    startRangeTaskName = startTask.Name;
                    endRangeTaskName = finishTask.Name;
                    startRangeTaskStart = startTask.EarlyStart;
                    endRangeTaskEnd = finishTask.EarlyFinish;
                }

                // Record original project start
                DateTime originalStart = currentProject.ProjectStart;

                // Get the calendar list
                List<string> calendarList = File.ReadAllLines(@"C:\WeatherFiles\WeatherNavigator\ParamList.txt").ToList();

                // Prepare to record the whole project data
                List<(int Year, DateTime Start, DateTime Finish, double Delay)> fullRecordedData = new List<(int, DateTime, DateTime, double)>();

                // Prepare to record the chosen task range data
                List<(int Year, DateTime Start, DateTime Finish, double Delay)> rangeRecordedData = new List<(int, DateTime, DateTime, double)>();

                // Custom calendar date ranges have been set at 01-01-2000 to 31-12-2072 to suit MSP date limits
                // so we iterate over 2001 to 2071 to keep away from edge cases.
                // The project will likely lie in the 2001 to 2071 range so record
                // the base duration with the project moved to 2075, outside the custom calendars' range...

                WorkingForm working = new WorkingForm();

                try
                {
                    working.Show();
                    System.Windows.Forms.Application.DoEvents();
                    projectApp.ScreenUpdating = false;
                    projectApp.StatusBar = "Compiling Weather Impact Report...";

                    int month = originalStart.Month;

                    // Clean (unaffected) full project baseline. Clamp the day so 29 Feb doesn't throw in 2075 (not a leap year)
                    int cleanDay = Math.Min(originalStart.Day, DateTime.DaysInMonth(2075, month));
                    newCleanStart = new DateTime(2075, month, cleanDay,
                                                 originalStart.Hour, originalStart.Minute, originalStart.Second,
                                                 originalStart.Millisecond, originalStart.Kind);

                    // Record unaffected duration project parameters
                    currentProject.ProjectStart = newCleanStart;
                    newCleanFinish = currentProject.ProjectFinish;
                    newCleanDuration = (newCleanFinish - newCleanStart).TotalHours;

                    // Clean (unaffected) task range baseline: the project is already at the 2075 start,
                    // so the task dates can be read directly
                    if (generateRangeReport)
                    {
                        newCleanRangeStart = startTask.EarlyStart;
                        newCleanRangeFinish = finishTask.EarlyFinish;
                        newCleanRangeDuration = (newCleanRangeFinish - newCleanRangeStart).TotalHours;
                    }

                    // Work out the exact number of iterations once, so the progress bar is accurate
                    int totalSteps = 0;
                    for (int y = 2001; y <= 2071; y++)
                    {
                        switch (rangeSelector)
                        {
                            case 1: totalSteps += 10; break;                               // -4 to +5 inclusive
                            case 2: totalSteps += DateTime.DaysInMonth(y, month); break;   // 1st to last day
                            default: totalSteps += 1; break;
                        }
                    }
                    sampleSize = totalSteps;

                    working.SetProgressMaximum(totalSteps);
                    fullRecordedData.Capacity = fullRecordedData.Count + totalSteps;

                    // Iterate through the years and record the impact of weather on the project duration,
                    // by comparing to the unaffected duration
                    int progressCounter = 0;
                    var sw = System.Diagnostics.Stopwatch.StartNew();
                    long lastUiUpdate = 0;

                    for (int year = 2001; year <= 2071; year++)
                    {
                        // clamp the day so 29 Feb (or 31st) doesn't throw in shorter months/years
                        int daysInMonth = DateTime.DaysInMonth(year, month);
                        int day = Math.Min(originalStart.Day, daysInMonth);

                        int startOffset, endOffset;
                        switch (rangeSelector)
                        {
                            case 1:
                                startOffset = -4; endOffset = 5;
                                break;
                            case 2:
                                startOffset = 1 - day;            // lands on the 1st
                                endOffset = daysInMonth - day;    // lands on the last day
                                break;
                            default:
                                startOffset = 0; endOffset = 0;
                                break;
                        }

                        // Build the base date once per year, using the clamped day
                        DateTime baseDate = new DateTime(year, month, day,
                                                originalStart.Hour, originalStart.Minute, originalStart.Second,
                                                originalStart.Millisecond, originalStart.Kind);

                        for (int offset = startOffset; offset <= endOffset; offset++)
                        {
                            progressCounter++;

                            // let the progress bar and gif update, at most ~10 times a second
                            if (sw.ElapsedMilliseconds - lastUiUpdate >= 100)
                            {
                                working.SetProgress(progressCounter);
                                System.Windows.Forms.Application.DoEvents();
                                lastUiUpdate = sw.ElapsedMilliseconds;
                            }

                            // span the check before and after the original start day
                            DateTime newStart = baseDate.AddDays(offset);

                            // Update the project start date
                            currentProject.ProjectStart = newStart;

                            // Record end date and new duration - full project
                            DateTime newFinish = currentProject.ProjectFinish;
                            double newDurationInHours = (newFinish - newStart).TotalHours;
                            double newDelayInHours = newDurationInHours - newCleanDuration;

                            // Record the new statistical data - full project
                            fullRecordedData.Add((year, newStart, newFinish, newDelayInHours));

                            // Update the task delay records - full project                            
                            fullDelayRecords.UpdateAllDelayRecords(currentProject);

                            // Do similar for the task range
                            if (generateRangeReport)
                            {
                                DateTime newRangeStart = startTask.EarlyStart;
                                DateTime newRangeFinish = finishTask.EarlyFinish;
                                double newRangeDurationInHours = (newRangeFinish - newRangeStart).TotalHours;
                                double newRangeDelayInHours = newRangeDurationInHours - newCleanRangeDuration;
                                rangeRecordedData.Add((year, newRangeStart, newRangeFinish, newRangeDelayInHours));

                                rangeDelayRecords.UpdateAllRangeDelayRecords(currentProject, startTask, finishTask);
                            }
                        }
                    }

                    working.SetProgress(totalSteps);   // finish at 100%
                }
                finally
                {
                    // Restore the project even if something failed part-way through
                    try
                    {
                        // Put the original start back in place
                        currentProject.ProjectStart = originalStart;
                    }
                    finally
                    {
                        working.Hide();
                        working.Dispose();
                        projectApp.StatusBar = false;
                        projectApp.ScreenUpdating = true;
                    }
                }

                //***************************************************************************************************//
                // Prepare Full Project Report
                //***************************************************************************************************//
                // Get statistics for the whole project...
                List<double> fullDelays = new List<double>();
                for (int x = 0; x < fullRecordedData.Count; x++)
                {
                    fullDelays.Add(fullRecordedData[x].Delay);
                }
                TimeStats.ResultExceedance statsEx = TimeStats.Calculate(fullDelays);

                // create the ScottPllot histogram for the report...
                List<int> intFullDelays = fullDelays
                .Select(d => (int)Math.Round(d, MidpointRounding.AwayFromZero))
                .ToList();

                string HistogramOutputDirectory = "C:\\WeatherFiles\\WeatherNavigator\\" + ref_fileN + "\\WeatherHistogram.png";
                HistogramGenerator.SaveDelayHistogram(intFullDelays, HistogramOutputDirectory, ScottPlot.Colors.Blue, 0.2);

                // 2. Use the existing image path directly (HistogramOutputDirectory already contains the full path + filename)
                string histogramImagePath = HistogramOutputDirectory;

                // get the calendars that the project is using, for the report

                SortedSet<string> usedCalendars = GetCalendars(currentProject);

                MigraWeatherImpactReportData MReportData = new MigraWeatherImpactReportData
                {
                    OutputDirectory = outputDirectory,
                    TotalSteps = sampleSize,
                    CalendarSet = usedCalendars,
                    Schedule = currentProject.Name.ToString(),
                    Northing = ref_Northing,
                    Easting = ref_Easting,
                    ProjectStartDate = originalStart,
                    //StartTaskName = startTaskName,
                    //EndTaskName = endTaskName,
                    //StartTaskStart = startTaskStart,
                    //EndTaskEnd = endTaskEnd,
                    DurationHours = (int)Math.Round(newCleanDuration, MidpointRounding.AwayFromZero),
                    DurationDays = (int)Math.Round(newCleanDuration / 24.0, MidpointRounding.AwayFromZero),
                    Calendars = calendarList,
                    Mean = new DelayStat(statsEx.Mean),
                    Min = new DelayStat(statsEx.Min),
                    Max = new DelayStat(statsEx.Max),
                    MeanE90 = new DelayStat(statsEx.MeanE90),
                    E0 = new DelayStat(statsEx.E0),
                    E10 = new DelayStat(statsEx.E10),
                    E20 = new DelayStat(statsEx.E20),
                    E30 = new DelayStat(statsEx.E30),
                    E40 = new DelayStat(statsEx.E40),
                    E50 = new DelayStat(statsEx.E50),
                    E60 = new DelayStat(statsEx.E60),
                    E70 = new DelayStat(statsEx.E70),
                    E80 = new DelayStat(statsEx.E80),
                    E90 = new DelayStat(statsEx.E90),
                    E100 = new DelayStat(statsEx.E100)
                };

                // (MReportData initialisation unchanged)

                string reportName = projectName + "_ImpactReport.pdf";
                string McombinedPdfFilePath = Path.Combine(@"C:\WeatherFiles\WeatherNavigator\Output Reports", reportName);

                // Part 1: MigraDoc report -> PDF bytes
                MigraDoc.DocumentObjectModel.Document Mfirst = MigraImpactReport.CreateDocument(
                    MReportData,
                    @"C:\WeatherFiles\Icons\WW.png",
                    histogramImagePath);

                byte[] firstPdf;
                using (var ms = new MemoryStream())
                {
                    var renderer = new MigraDoc.Rendering.PdfDocumentRenderer { Document = Mfirst };
                    renderer.RenderDocument();
                    renderer.PdfDocument.Save(ms, false);
                    firstPdf = ms.ToArray();
                }

                // Part 2:
                byte[] secondPdf = fullDelayRecords.ToPdfBytes();

                // Merge with PDFsharp
                PdfMerger.Merge(new[] { firstPdf, secondPdf }, McombinedPdfFilePath);

                ShowPdfFile(McombinedPdfFilePath);

                //**********************************************************************************************************//
                // Prepare Task Range  Report
                //**********************************************************************************************************//
                if (!generateRangeReport)
                {
                    return; // Exit if the range report is not requested
                }
                // Get statistics for the task range...
                List<double> taskRangeDelays = new List<double>();
                for (int x = 0; x < rangeRecordedData.Count; x++)
                {
                    taskRangeDelays.Add(rangeRecordedData[x].Delay);
                }
                TimeStats.ResultExceedance rangeStatsEx = TimeStats.Calculate(taskRangeDelays);

                // create the ScottPllot histogram for the report...
                List<int> intTaskRangeDelays = taskRangeDelays
                .Select(d => (int)Math.Round(d, MidpointRounding.AwayFromZero))
                .ToList();

                string rangeHistogramOutputDirectory = "C:\\WeatherFiles\\WeatherNavigator\\" + ref_fileN + "\\RangeWeatherHistogram.png";
                HistogramGenerator.SaveDelayHistogram(intTaskRangeDelays, rangeHistogramOutputDirectory, ScottPlot.Colors.Blue, 0.2);

                // 2. Use the existing image path directly (HistogramOutputDirectory already contains the full path + filename)
                string rangeHistogramImagePath = rangeHistogramOutputDirectory;

                MigraTaskRangeReportData MRangeReportData = new MigraTaskRangeReportData
                {
                    OutputDirectory = outputDirectory,
                    TotalSteps = sampleSize,
                    StartTaskName = startRangeTaskName,
                    EndTaskName = endRangeTaskName,
                    StartTaskStart = startRangeTaskStart,
                    EndTaskEnd = endRangeTaskEnd,
                    RangeDurationHours = (int)Math.Round(newCleanRangeDuration, MidpointRounding.AwayFromZero),
                    RangeDurationDays = (int)Math.Round(newCleanRangeDuration / 24.0, MidpointRounding.AwayFromZero),
                    Mean = new DelayStat(rangeStatsEx.Mean),
                    Min = new DelayStat(rangeStatsEx.Min),
                    Max = new DelayStat(rangeStatsEx.Max),
                    MeanE90 = new DelayStat(rangeStatsEx.MeanE90),
                    E0 = new DelayStat(rangeStatsEx.E0),
                    E10 = new DelayStat(rangeStatsEx.E10),
                    E20 = new DelayStat(rangeStatsEx.E20),
                    E30 = new DelayStat(rangeStatsEx.E30),
                    E40 = new DelayStat(rangeStatsEx.E40),
                    E50 = new DelayStat(rangeStatsEx.E50),
                    E60 = new DelayStat(rangeStatsEx.E60),
                    E70 = new DelayStat(rangeStatsEx.E70),
                    E80 = new DelayStat(rangeStatsEx.E80),
                    E90 = new DelayStat(rangeStatsEx.E90),
                    E100 = new DelayStat(rangeStatsEx.E100)
                };

                // (MRangeReportData initialisation)
                // CHECK THIS:
                string rangeReportName = projectName + "_RangeImpactReport.pdf";
                string MRangeCombinedPdfFilePath = Path.Combine(@"C:\WeatherFiles\WeatherNavigator\Output Reports", rangeReportName);

                // Part 1: MigraDoc report -> PDF bytes
                MigraDoc.DocumentObjectModel.Document MRangefirst = MigraRangeImpactReport.CreateRangeDocument(
                    MRangeReportData,
                    rangeHistogramImagePath);

                byte[] firstRangePdf;
                using (var ms = new MemoryStream())
                {
                    var rangeRenderer = new MigraDoc.Rendering.PdfDocumentRenderer { Document = MRangefirst };
                    rangeRenderer.RenderDocument();
                    rangeRenderer.PdfDocument.Save(ms, false);
                    firstRangePdf = ms.ToArray();
                }

                // Part 2:
                byte[] secondRangePdf = rangeDelayRecords.ToPdfBytes();

                // Merge with PDFsharp
                PdfMerger.Merge(new[] { firstRangePdf, secondRangePdf }, MRangeCombinedPdfFilePath);

                ShowPdfFile(MRangeCombinedPdfFilePath);
                //**********************************************************************************************************//
                // Finished Preparing Task Range  Report
                //**********************************************************************************************************//

            }
            catch (Exception ex)
            {
                // Handle exceptions appropriately (logging, user feedback, etc.)
                System.Diagnostics.Debug.WriteLine($"Error: {ex}");
                System.Windows.Forms.MessageBox.Show($"An error occurred: {ex.Message}");
            }
            finally
            {
                // Release COM objects to avoid memory leaks
                if (currentProject != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(currentProject);
                if (projectApp != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(projectApp);
            }
        }

        public static void ShowPdfFile(string pdfFilePath)
        {
            if (!File.Exists(pdfFilePath))
                throw new FileNotFoundException("Generated PDF was not found.", pdfFilePath);

            var startInfo = new ProcessStartInfo
            {
                FileName = pdfFilePath,
                UseShellExecute = true
            };

            Process.Start(startInfo);
        }

public void AddSingleGateTask(
    MSP.Application projectApp,
    MSP.Project currentProject,
    int taskUniqueID,
    string windowCalendar,
    string previousCalendar = null)
{
    Log($"Started AddSingleGateTask for task UID: {taskUniqueID}");
    try
    {
        if (currentProject == null || currentProject.Tasks == null)
            return;

        MSP.Task original = null;
        try
        {
            original = currentProject.Tasks.UniqueID[taskUniqueID];
        }
        catch
        {
            original = null;
        }

        if (original == null)
        {
            Log($"Task with UID {taskUniqueID} not found.");
            return;
        }

        if (original.Text6 == "WindowGate")
        {
            Log($"Task UID={taskUniqueID} is a gate. Skipping.");
            return;
        }

        // Gate already exists if the original links to a task marked as a gate
        if (int.TryParse(original.Text2, out int existingUid) && existingUid > 0)
        {
            MSP.Task existing = null;
            try
            {
                existing = currentProject.Tasks.UniqueID[existingUid];
            }
            catch
            {
                existing = null;
            }

            if (existing != null && existing.Text6 == "WindowGate")
            {
                Log($"Gate for task UID={taskUniqueID} already exists. Skipping.");
                return;
            }
        }

        // Read everything from the original before changing anything
        string trueOriginalCalendar = string.IsNullOrEmpty(previousCalendar)
            ? original.Calendar
            : previousCalendar;
        string originalPredecessors = original.Predecessors;
        string originalSuccessors = original.Successors;
        string originalName = original.Name;
        int originalUid = original.UniqueID;

        // Create the gate first, so a failure leaves the original untouched
        MSP.Task gate;
        try
        {
            gate = currentProject.Tasks.Add(originalName + " - Gate", currentProject.Tasks.Count + 1);
        }
        catch (Exception ex)
        {
            Log($"Could not create gate for UID={originalUid}: {ex.Message}");
            return;
        }

        // Gate runs on the window calendar and holds the original's real calendar for removal
        gate.Duration = projectApp.DurationValue("1 hrs");
        gate.Calendar = windowCalendar;
        gate.Predecessors = originalPredecessors;
        gate.Text2 = originalUid.ToString();
        gate.Text3 = trueOriginalCalendar;
        gate.Text4 = originalPredecessors;
        gate.Text5 = originalSuccessors;
        gate.Text6 = "WindowGate";

        // Original runs on 24 Hours and follows the gate
        original.Text2 = gate.UniqueID.ToString();
        original.Text4 = originalPredecessors;
        original.Text5 = originalSuccessors;
        original.Calendar = "24 Hours";
        original.Predecessors = gate.ID + "SS";

        Log($"Added gate '{gate.Name}' for original '{originalName}' (original calendar '{trueOriginalCalendar}', window calendar '{windowCalendar}').");
    }
    catch (Exception ex)
    {
        Log($"Exception in AddSingleGateTask: {ex.Message}");
    }
}

        public void RemoveSingleGateTask(MSP.Application projectApp, MSP.Project currentProject, int taskUniqueID)
        {
            Log($"Started RemoveSingleGateTask for task UID: {taskUniqueID}");
            try
            {
                if (currentProject == null || currentProject.Tasks == null)
                    return;

                MSP.Task original = null;
                try
                {
                    original = currentProject.Tasks.UniqueID[taskUniqueID];
                }
                catch
                {
                    original = null;
                }

                if (original == null)
                {
                    Log($"Task with UID {taskUniqueID} not found.");
                    return;
                }

                string linkText = original.Text2;
                if (string.IsNullOrEmpty(linkText) || !int.TryParse(linkText, out int gateUid) || gateUid <= 0)
                {
                    Log($"No gate link on task UID={taskUniqueID}.");
                    return;
                }

                MSP.Task gate = null;
                try
                {
                    gate = currentProject.Tasks.UniqueID[gateUid];
                }
                catch
                {
                    gate = null;
                }

                if (gate == null || gate.Text6 != "WindowGate")
                {
                    Log($"Linked gate UID={gateUid} not found or is not a gate. Clearing stale link.");
                    original.Text2 = "";
                    return;
                }

                string gateName = gate.Name;
                string restoredCalendar = gate.Text3;
                string restoredPredecessors = gate.Text4 ?? "";

                if (!string.IsNullOrEmpty(restoredCalendar))
                    original.Calendar = restoredCalendar;

                original.Predecessors = restoredPredecessors;
                original.Text2 = "";
                original.Text3 = "";
                original.Text4 = "";
                original.Text5 = "";

                gate.Delete();

                Log($"Removed gate task '{gateName}' and restored original task '{original.Name}'.");
            }
            catch (Exception ex)
            {
                Log($"Exception in RemoveSingleGateTask: {ex.Message}");
            }
        }

        public void ProcessGates(
            MSP.Application projectApp,
            MSP.Project currentProject,
            int taskUniqueID,
            string newCalendar, string previousCalendar)
        {
            if (_processingGates)
                return; // prevent re-entrancy

            _processingGates = true;

            try
            {
                if (currentProject == null || currentProject.Tasks == null)
                    return;

                MSP.Task task = currentProject.Tasks.UniqueID[taskUniqueID];

                if (task == null)
                {
                    Log($"Task UID={taskUniqueID} not found.");
                    return;
                }

                if (task.Text6 == "WindowGate")
                {
                    Log($"Task UID={taskUniqueID} is a gate. Ignoring calendar change.");
                    return;
                }

                bool isWindowCalendar =
                    !string.IsNullOrEmpty(newCalendar) &&
                    newCalendar.IndexOf("Window",
                        StringComparison.OrdinalIgnoreCase) >= 0;


                // Find existing gate (if any)
                MSP.Task gate = null;

                if (!string.IsNullOrEmpty(task.Text2))
                {
                    try
                    {
                        gate = currentProject.Tasks.UniqueID[int.Parse(task.Text2)];
                    }
                    catch
                    {
                        gate = null;
                    }
                }

                if (gate != null && gate.Text6 != "WindowGate")
                    gate = null;

                bool gateExists = gate != null;


                Log($"ProcessGates UID={taskUniqueID}, NewCalendar='{newCalendar}', GateExists={gateExists}");


                //
                // Case 1:
                // No gate exists and user selected a normal calendar.
                //
                if (!gateExists && !isWindowCalendar)
                {
                    if (!string.IsNullOrEmpty(task.Text2))
                        task.Text2 = "";
                    Log("No gate and no Window calendar. Nothing to do.");
                    return;
                }


                //
                // Case 2:
                // No gate exists and user selected a Window calendar.
                //
                if (!gateExists && isWindowCalendar)
                {
                    Log("Window calendar selected and no gate exists. Adding gate.");

                    AddSingleGateTask(
                        projectApp,
                        currentProject,
                        taskUniqueID,
                        newCalendar,
                        previousCalendar);

                    return;
                }


                //
                // Case 3:
                // Gate exists and user selected a non-Window calendar.
                //
                if (gateExists && !isWindowCalendar)
                {
                    Log("Non-Window calendar selected and gate exists. Removing gate.");

                    RemoveSingleGateTask(projectApp, currentProject, taskUniqueID);

                    // The user's choice takes priority over the restored original
                    task.Calendar = newCalendar;
                    return;
                }

                //
                // Case 4:
                // Gate exists and user selected another Window calendar.
                // Update the existing gate in place. Removing and re-adding it would
                // change its ID and move it to the end of the task list.
                //
                if (gateExists && isWindowCalendar)
                {
                    Log("Window calendar changed while gate exists. Updating gate calendar.");

                    // The gate runs on the new Window calendar
                    gate.Calendar = newCalendar;

                    // The original task must stay on 24 Hours, since the user's edit
                    // has just put the Window calendar on it
                    task.Calendar = "24 Hours";

                    // gate.Text3 still holds the true original calendar, so leave it alone.
                    // Predecessors and the gate link are also unchanged.

                    return;
                }

            }
            catch (Exception ex)
            {
                Log($"Exception in ProcessGates: {ex}");
            }
            finally
            {
                _processingGates = false;
            }
        }



        private static void Log(string message)
        {
            try
            {
                System.IO.File.AppendAllText(
                    @"C:\VSLogs\weathercalc_addin.log",
                    $"{DateTime.Now:HH:mm:ss.fff}  {message}{Environment.NewLine}");
            }
            catch { /* never let logging itself crash the handler */ }
        }

        public SortedSet<string> GetCalendars(MSP.Project currentProject)
        {
            var calendarSet = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
            if (currentProject == null || currentProject.Tasks == null)
                return calendarSet;
            foreach (MSP.Task t in currentProject.Tasks)
            {
                if (t == null) continue;
                if (!string.IsNullOrEmpty(t.Calendar))
                    calendarSet.Add(t.Calendar);
            }
            return calendarSet;
        }
    }
}
