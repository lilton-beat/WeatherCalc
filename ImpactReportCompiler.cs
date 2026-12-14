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

using DocumentFormat.OpenXml.Office2021.DocumentTasks;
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
                string projectName = Path.GetFileNameWithoutExtension(currentProject.FullName);
                string outputDirectory = Path.Combine(@"C:\WeatherFiles\WeatherNavigator\Output Reports");

                DelayRecords fullDelayRecords = new DelayRecords();
                fullDelayRecords.SetUpFullDelayLists(currentProject.Tasks);

                /*
                DelayRecords rangeDelayRecords = new DelayRecords();
                if (generateRangeReport)
                {
                    rangeDelayRecords.SetUpRangeDelayLists(currentProject.Tasks, startTask, finishTask);
                    startRangeTaskName = startTask.Name;
                    endRangeTaskName = finishTask.Name;
                    startRangeTaskStart = startTask.EarlyStart;
                    endRangeTaskEnd = finishTask.EarlyFinish;
                }
                */

                DateTime originalStart = currentProject.ProjectStart;
                // check that the original start date is withn the range of 2003 to 2073
                if (originalStart.Year < 2003 || originalStart.Year > 2073)
                {
                    System.Windows.Forms.MessageBox.Show("The project start date is outside the range of 2003 to 2073. Please adjust the project start date and try again.", "Invalid Project Start Date", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                List<string> calendarList = File.ReadAllLines(@"C:\WeatherFiles\WeatherNavigator\ParamList.txt").ToList();

                List<(int Year, DateTime Start, DateTime Finish, double Delay)> fullRecordedData = new List<(int, DateTime, DateTime, double)>();

                List<(int Year, DateTime Start, DateTime Finish, double Delay)> rangeRecordedData = new List<(int, DateTime, DateTime, double)>();

                // Custom calendar date ranges have been set at 01-01-2002 to 31-12-2074 to suit MSP date limits
                // so we iterate over 2003 to 2073 to keep away from edge cases.
                // The project will likely lie in the 2003 to 2073 range so record
                // the base duration with the project moved to 2080, outside the custom calendars' range...

                WorkingForm working = new WorkingForm();

                // Cache tasks before the loops to avoid COM calls
                MSP.Tasks cachedTasks = currentProject.Tasks;

                try
                {
                    working.Show();
                    System.Windows.Forms.Application.DoEvents();
                    projectApp.ScreenUpdating = false;
                    projectApp.StatusBar = "Compiling Weather Impact Report...";

                    int month = originalStart.Month;

                    // Clean (unaffected) full project baseline
                    int cleanDay = Math.Min(originalStart.Day, DateTime.DaysInMonth(2080, month));
                    newCleanStart = new DateTime(2080, month, cleanDay,
                                                 originalStart.Hour, originalStart.Minute, originalStart.Second,
                                                 originalStart.Millisecond, originalStart.Kind);

                    currentProject.ProjectStart = newCleanStart;
                    newCleanFinish = currentProject.ProjectFinish;
                    newCleanDuration = (newCleanFinish - newCleanStart).TotalHours;

                    if (generateRangeReport)
                    {
                        newCleanRangeStart = startTask.EarlyStart;
                        newCleanRangeFinish = finishTask.EarlyFinish;
                        newCleanRangeDuration = (newCleanRangeFinish - newCleanRangeStart).TotalHours;
                    }

                    int totalSteps = 0;
                    for (int y = 2003; y <= 2073; y++)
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
                    fullRecordedData.Capacity = totalSteps;  // Start fresh, no existing items
                    rangeRecordedData.Capacity = totalSteps;  // Add this too

                    int progressCounter = 0;
                    var sw = System.Diagnostics.Stopwatch.StartNew();
                    long lastUiUpdate = 0;

                    // Cache tasks before the loops to avoid COM calls
                    //var cachedTasks = currentProject.Tasks.Cast<MSP.Task>().ToList();

                    for (int year = 2003; year <= 2073; year++)
                    {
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

                        DateTime baseDate = new DateTime(year, month, day,
                                                originalStart.Hour, originalStart.Minute, originalStart.Second,
                                                originalStart.Millisecond, originalStart.Kind);

                        for (int offset = startOffset; offset <= endOffset; offset++)
                        {
                            progressCounter++;

                            if (sw.ElapsedMilliseconds - lastUiUpdate >= 100)
                            {
                                working.SetProgress(progressCounter);
                                System.Windows.Forms.Application.DoEvents();
                                lastUiUpdate = sw.ElapsedMilliseconds;
                            }

                            DateTime newStart = baseDate.AddDays(offset);

                            currentProject.ProjectStart = newStart;

                            DateTime newFinish = currentProject.ProjectFinish;
                            double newDurationInHours = (newFinish - newStart).TotalHours;
                            double newDelayInHours = newDurationInHours - newCleanDuration;

                            fullRecordedData.Add((year, newStart, newFinish, newDelayInHours));

                            fullDelayRecords.UpdateAllDelayRecords(cachedTasks);

                            if (generateRangeReport)
                            {
                                DateTime newRangeStart = startTask.EarlyStart;
                                DateTime newRangeFinish = finishTask.EarlyFinish;
                                double newRangeDurationInHours = (newRangeFinish - newRangeStart).TotalHours;
                                double newRangeDelayInHours = newRangeDurationInHours - newCleanRangeDuration;
                                rangeRecordedData.Add((year, newRangeStart, newRangeFinish, newRangeDelayInHours));

                                //rangeDelayRecords.UpdateAllDelayRecords(cachedTasks);
                            }
                        }
                    }

                    working.SetProgress(totalSteps);
                }
                finally
                {
                    try
                    {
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

                List<double> fullDelays = fullRecordedData.Select(r => r.Delay).ToList();

                TimeStats.ResultExceedance statsEx = TimeStats.Calculate(fullDelays);

                List<int> intFullDelays = fullDelays
                .Select(d => (int)Math.Round(d, MidpointRounding.AwayFromZero))
                .ToList();

                string HistogramOutputDirectory = "C:\\WeatherFiles\\WeatherNavigator\\" + ref_fileN + "\\WeatherHistogram.png";
                HistogramGenerator.SaveDelayHistogram(intFullDelays, HistogramOutputDirectory, ScottPlot.Colors.Blue, 0.2);

                string histogramImagePath = HistogramOutputDirectory;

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

                string reportName = projectName + "_ImpactReport.pdf";
                string McombinedPdfFilePath = Path.Combine(@"C:\WeatherFiles\WeatherNavigator\Output Reports", reportName);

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

                byte[] secondPdf = fullDelayRecords.ToPdfBytes();

                PdfMerger.Merge(new[] { firstPdf, secondPdf }, McombinedPdfFilePath);

                ShowPdfFile(McombinedPdfFilePath);

                //**********************************************************************************************************//
                // Prepare Task Range  Report
                //**********************************************************************************************************//
                if (!generateRangeReport)
                    return;

                startRangeTaskName = startTask.Name;
                endRangeTaskName = finishTask.Name;
                startRangeTaskStart = startTask.EarlyStart;
                endRangeTaskEnd = finishTask.EarlyFinish;

                DelayRecords rangeDelayRecords =
                    fullDelayRecords.CreateDelayRecordsSubset(fullDelayRecords, cachedTasks, startTask, finishTask);

                List<double> taskRangeDelays = rangeRecordedData.Select(r => r.Delay).ToList();

                TimeStats.ResultExceedance rangeStatsEx = TimeStats.Calculate(taskRangeDelays);

                List<int> intTaskRangeDelays = taskRangeDelays
                .Select(d => (int)Math.Round(d, MidpointRounding.AwayFromZero))
                .ToList();

                string rangeHistogramOutputDirectory = "C:\\WeatherFiles\\WeatherNavigator\\" + ref_fileN + "\\RangeWeatherHistogram.png";
                HistogramGenerator.SaveDelayHistogram(intTaskRangeDelays, rangeHistogramOutputDirectory, ScottPlot.Colors.Blue, 0.2);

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

                string rangeReportName = projectName + "_RangeImpactReport.pdf";
                string MRangeCombinedPdfFilePath = Path.Combine(@"C:\WeatherFiles\WeatherNavigator\Output Reports", rangeReportName);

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

                byte[] secondRangePdf = rangeDelayRecords.ToPdfBytes();

                PdfMerger.Merge(new[] { firstRangePdf, secondRangePdf }, MRangeCombinedPdfFilePath);

                ShowPdfFile(MRangeCombinedPdfFilePath);
                //**********************************************************************************************************//
                // Finished Preparing Task Range  Report
                //**********************************************************************************************************//

            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error: {ex}");
                System.Windows.Forms.MessageBox.Show($"An error occurred: {ex.Message}");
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

        string trueOriginalCalendar = string.IsNullOrEmpty(previousCalendar)
            ? original.Calendar
            : previousCalendar;
        string originalPredecessors = original.Predecessors;
        string originalSuccessors = original.Successors;
        string originalName = original.Name;
        int originalUid = original.UniqueID;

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

        gate.Duration = projectApp.DurationValue("1 hrs");
        gate.Calendar = windowCalendar;
        gate.Predecessors = originalPredecessors;
        gate.Text2 = originalUid.ToString();
        gate.Text3 = trueOriginalCalendar;
        gate.Text4 = originalPredecessors;
        gate.Text5 = originalSuccessors;
        gate.Text6 = "WindowGate";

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
                return;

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

                if (!gateExists && !isWindowCalendar)
                {
                    if (!string.IsNullOrEmpty(task.Text2))
                        task.Text2 = "";
                    Log("No gate and no Window calendar. Nothing to do.");
                    return;
                }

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

                if (gateExists && !isWindowCalendar)
                {
                    Log("Non-Window calendar selected and gate exists. Removing gate.");

                    RemoveSingleGateTask(projectApp, currentProject, taskUniqueID);

                    task.Calendar = newCalendar;
                    return;
                }

                if (gateExists && isWindowCalendar)
                {
                    Log("Window calendar changed while gate exists. Updating gate calendar.");

                    gate.Calendar = newCalendar;

                    task.Calendar = "24 Hours";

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
            catch { }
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
