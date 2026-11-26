
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using MigraDoc.DocumentObjectModel;
using MigraDoc.Rendering;
using PdfSharp.Fonts;
using MSP = Microsoft.Office.Interop.MSProject; // adjust if your alias differs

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


// NuGet: PDFsharp-MigraDoc (no QuestPDF needed by this class)

public class DelayRecords
{
    public List<TaskRecord> extendedTaskList { get; } = new List<TaskRecord>();
    public List<TaskRecord> delayedWindowTaskList { get; } = new List<TaskRecord>();

    // add a method to add all of the project's tasks to the lists:
    public void SetUpFullDelayLists(MSP.Project project)
    {
        if (project == null)
            return;

        foreach (MSP.Task task in project.Tasks)
        {
            if (task == null) continue;
            AddTask(project, task);
        }
    }

    public void SetUpRangeDelayLists(MSP.Project project, MSP.Task startTask, MSP.Task finishTask)
    {
        if (project == null || startTask == null || finishTask == null)
            return;

        foreach (MSP.Task task in project.Tasks)
        {
            if (task == null) continue;
            // add tasks within and including the range startTask to FinishTask           
            if (task.ID >= startTask.ID && task.ID <= finishTask.ID) 
            {
                // add to extendedTaskList
                AddTask(project, task);           
                MSP.Task gateTask = FindAssociatedGateTask(project, task);
                if (gateTask != null)
                {
                    // add to delayedWindowTaskList
                    AddTask(project, gateTask);
                }
            }
        }
    }

    public void AddTask(MSP.Project project, MSP.Task task)
    {
        if (task == null || task.Calendar == "None")
            return;

        bool isGate = IsGateTask(task.Name);
        var targetList = isGate ? delayedWindowTaskList : extendedTaskList;

        // Already added (e.g. a gate inside the range that is also found via its base task)
        if (targetList.Any(r => r.TaskUniqueId == task.UniqueID))
            return;

        targetList.Add(new TaskRecord
        {
            TaskUniqueId = task.UniqueID,
            TaskId = task.ID,
            TaskName = task.Name,
            TaskDuration = task.Duration / 60.0
        });
    }

    private void UpdateExtendedTask(MSP.Task task)
    {
        var record = extendedTaskList.FirstOrDefault(r => r.TaskUniqueId == task.UniqueID);
        if (record == null)
            return;

        // Cache all COM calls
        var taskStart = task.Start;
        var taskFinish = task.Finish;

        // Validate dates exist
        if (taskStart == null || taskFinish == null)
            return;

        double elapsedHours = (taskFinish - taskStart).TotalHours;
        double delay = elapsedHours - record.TaskDuration;

        if (Math.Abs(delay) > 0.01)  // Account for floating-point precision
        {
            record.TaskDelayFrequency++;
            record.DelaySum += delay;
            record.TaskMeanDelay = record.DelaySum / record.TaskDelayFrequency;
        }
    }

    private void UpdateDelayedWindowTaskList(MSP.Task gate)
    {
        var record = delayedWindowTaskList.FirstOrDefault(r => r.TaskUniqueId == gate.UniqueID);
        if (record == null)
            return;

        var gateStart = gate.Start;
        if (gateStart == null)
            return;

        DateTime? latestFinish = GetLatestPredecessorFinish(gate);
        if (!latestFinish.HasValue)
            return;

        double elapsedHours = (gateStart - latestFinish).TotalHours;

        if (elapsedHours > 0)
        {
            record.TaskDelayFrequency++;
            record.DelaySum += elapsedHours;
            record.TaskMeanDelay = record.DelaySum / (double)record.TaskDelayFrequency;
        }
    }

    public void UpdateTask(MSP.Task task)
    {
        if (task == null)
            return;
        if (IsGateTask(task.Name))
        { 
        UpdateDelayedWindowTaskList(task);
    }
        else
            UpdateExtendedTask(task);
    }

    public void UpdateAllDelayRecords(MSP.Project project)
    {
        if (project == null)
            return;

        foreach (MSP.Task task in project.Tasks)
        {
            UpdateTask(task);
        }
    }

    public void UpdateAllRangeDelayRecords(MSP.Project project, MSP.Task startTask, MSP.Task finishTask)
    {
        if (project == null || startTask == null || finishTask == null)
            return;

        foreach (MSP.Task task in project.Tasks)
        {
            if (task == null)
                continue;

            bool inRange = task.ID >= startTask.ID && task.ID <= finishTask.ID;

            // A gate added for a task in the range may itself be outside the ID range
            bool isListedGate = IsGateTask(task.Name) &&
                                delayedWindowTaskList.Any(r => r.TaskUniqueId == task.UniqueID);

            if (inRange || isListedGate)
                UpdateTask(task);
        }
    }

    private DateTime? GetLatestPredecessorFinish(MSP.Task task)
    {
        DateTime? latest = null;

        foreach (MSP.Task predecessor in task.PredecessorTasks)
        {
            if (predecessor == null)
                continue;

            DateTime finish = predecessor.Finish;
            if (!latest.HasValue || finish > latest.Value)
                latest = finish;
        }

        return latest;
    }

    private static bool IsGateTask(string name) =>
        name?.IndexOf("gate", StringComparison.OrdinalIgnoreCase) >= 0;

    private static MSP.Task FindAssociatedGateTask(MSP.Project project, MSP.Task task)
    {
        if (project == null || task == null || IsGateTask(task.Name))
            return null;

        string baseName = (task.Name ?? "").Trim();

        foreach (MSP.Task found in project.Tasks)
        {
            if (found == null || !IsGateTask(found.Name))
                continue;

            // "Helicopter Crew Change - Gate" -> "Helicopter Crew Change"
            string stripped = System.Text.RegularExpressions.Regex
                .Replace(found.Name, @"\s*[-–—:]*\s*gate\s*$", "", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
                .Trim();

            if (string.Equals(stripped, baseName, StringComparison.OrdinalIgnoreCase))
                return found;
        }
        return null;
    }

    public void SaveToFile(string FP)
    {
        if (string.IsNullOrEmpty(FP))
            return;

        try
        {
            using (StreamWriter writer = new StreamWriter(FP, false, System.Text.Encoding.UTF8))
            {
                WriteSection(writer, "EXTENDED TASKS", extendedTaskList);
                writer.WriteLine();
                WriteSection(writer, "DELAYED WINDOW TASKS (GATES)", delayedWindowTaskList);
            }
        }
        catch (System.Exception ex)
        {
            Debug.WriteLine($"Error writing to file: {ex.Message}");
        }
    }

    private void WriteSection(StreamWriter writer, string title, List<TaskRecord> tasks)
    {
        writer.WriteLine(title);
        writer.WriteLine(new string('-', 80));
        writer.WriteLine("{0,-50} {1,-10} {2,-10} {3,-10}",
            "Task Name", "Duration", "Delay", "Mean");
        writer.WriteLine("{0,-50} {1,-10} {2,-10} {3,-10}",
           "", "", "Freq.", "Delay");
        writer.WriteLine(new string('-', 80));

        foreach (var task in tasks.OrderByDescending(t => t.DelaySum))
        {
            if (task.TaskDelayFrequency == 0 || task.TaskDuration == 0)
                continue; // Skip tasks with no delays or zero duration (summary tasks)

            writer.WriteLine("{0,-50} {1,-10:F2} {2,-10} {3,-10:F2}",
                TruncateTaskName(task.TaskName, 48),
                task.TaskDuration,
                task.TaskDelayFrequency,
                task.TaskMeanDelay);
        }
    }

    private string TruncateTaskName(string name, int maxLength)
    {
        return name?.Length > maxLength ? name.Substring(0, maxLength - 3) + "..." : name ?? "";
    }

    // ---------------------------------------------------------------------
    // PDF output (PDFsharp / MigraDoc)
    // ---------------------------------------------------------------------

    // Builds the report and saves it as a PDF file.
    public void SaveToPDF(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
            return;

        try
        {
            var renderer = new PdfDocumentRenderer { Document = CreateDocument() };
            renderer.RenderDocument();
            renderer.PdfDocument.Save(filePath);
        }
        catch (System.Exception ex)
        {
            Debug.WriteLine($"Error writing PDF: {ex.Message}");
        }
    }

    // Builds the report as PDF bytes (handy for merging with other PDFs in memory).
    public byte[] ToPdfBytes()
    {
        var renderer = new PdfDocumentRenderer { Document = CreateDocument() };
        renderer.RenderDocument();

        using (var ms = new MemoryStream())
        {
            renderer.PdfDocument.Save(ms, false);
            return ms.ToArray();
        }
    }

    // Builds the report as a MigraDoc Document without rendering it.
    public Document CreateDocument()
    {
        // Needed once per app run for the Core build of PDFsharp on Windows.
        if (!GlobalFontSettings.UseWindowsFontsUnderWindows)
            GlobalFontSettings.UseWindowsFontsUnderWindows = true;

        var document = new Document();

        // Default text style (10pt)
        var normal = document.Styles[StyleNames.Normal];
        normal.Font.Name = "Arial";
        normal.Font.Size = 10;

        var section = document.AddSection();
        section.PageSetup.PageFormat = PageFormat.A4;
        section.PageSetup.LeftMargin = Unit.FromCentimeter(1.5);
        section.PageSetup.RightMargin = Unit.FromCentimeter(1.5);
        section.PageSetup.TopMargin = Unit.FromCentimeter(1.5);
        section.PageSetup.BottomMargin = Unit.FromCentimeter(1.5);

        AddTaskSection(section, "EXTENDED TASKS", extendedTaskList, 0);
        AddTaskSection(section, "DELAYED TASKS", delayedWindowTaskList, 16);

        // Notes block
        AddNote(section, "", 16);
        AddNote(section, "Durations and delays are measured in hours");
        AddNote(section, "Extended tasks are tasks split as required to suit available working weather, so this is a measure of increase in duration between start and finish dates");
        AddNote(section, "Delayed tasks are tasks requiring a weather window so this is a measure of delay until a suitable period of working weather is available. If that period is long enough, windowed tasks will be completed in continuity without awaiting the next window");
        AddNote(section, "Tasks are sorted by frequency x mean delay, tasks with zero delay are excluded");

        return document;
    }

    private static void AddNote(Section section, string text, double spaceBefore = 0)
    {
        var p = section.AddParagraph(text);
        p.Format.SpaceBefore = spaceBefore;
        p.Format.SpaceAfter = 2;
    }

    private static void AddTaskSection(
        Section section,
        string title,
        IEnumerable<TaskRecord> tasks,
        double spaceBefore)
    {
        const double contentWidthCm = 21.0 - 3.0; // A4 width minus left/right margins

        var rows = tasks
            .Where(task => task.TaskDelayFrequency != 0 && task.TaskDuration != 0)
            .OrderByDescending(task => task.DelaySum)
            .ToList();

        var heading = section.AddParagraph(title);
        heading.Format.Font.Size = 14;
        heading.Format.Font.Bold = true;
        heading.Format.SpaceBefore = spaceBefore;
        heading.Format.SpaceAfter = 4;
        heading.Format.KeepWithNext = true;

        var table = section.AddTable();
        table.Borders.Visible = false;
        table.TopPadding = 3;
        table.BottomPadding = 3;
        table.LeftPadding = 0;
        table.RightPadding = 4;

        // Relative widths 1 : 4 : 1 : 1 : 1
        double unit = contentWidthCm / 8.0;
        table.AddColumn(Unit.FromCentimeter(unit * 1));   // Task ID
        table.AddColumn(Unit.FromCentimeter(unit * 4));   // Task name
        table.AddColumn(Unit.FromCentimeter(unit * 1));   // Duration
        table.AddColumn(Unit.FromCentimeter(unit * 1));   // Delay frequency
        table.AddColumn(Unit.FromCentimeter(unit * 1));   // Mean delay

        // Header row (bold, bottom border, repeats if the table runs onto a new page)
        var header = table.AddRow();
        header.HeadingFormat = true;
        header.Format.Font.Bold = true;
        header.Borders.Bottom.Width = 1;
        header.Cells[0].AddParagraph("Task ID");
        header.Cells[1].AddParagraph("Task Name");
        header.Cells[2].AddParagraph("Duration");
        header.Cells[3].AddParagraph("Delay Freq.");
        header.Cells[4].AddParagraph("Mean Delay");
        for (int c = 2; c <= 4; c++)
            header.Cells[c].Format.Alignment = ParagraphAlignment.Right;

        foreach (var task in rows)
        {
            var row = table.AddRow();
            row.Cells[0].AddParagraph(task.TaskId.ToString(CultureInfo.CurrentCulture));
            row.Cells[1].AddParagraph(PDFTruncateTaskName(task.TaskName, 48));
            row.Cells[2].AddParagraph(task.TaskDuration.ToString("F2", CultureInfo.CurrentCulture));
            row.Cells[3].AddParagraph(task.TaskDelayFrequency.ToString(CultureInfo.CurrentCulture));
            row.Cells[4].AddParagraph(task.TaskMeanDelay.ToString("F2", CultureInfo.CurrentCulture));
            for (int c = 2; c <= 4; c++)
                row.Cells[c].Format.Alignment = ParagraphAlignment.Right;
        }
    }

    private static string PDFTruncateTaskName(string name, int maxLength)
    {
        if (string.IsNullOrEmpty(name) || name.Length <= maxLength)
            return name ?? "";

        return name.Substring(0, maxLength - 3) + "...";
    }
}

public class TaskRecord
{
    public int TaskUniqueId { get; set; }
    public int TaskId { get; set; }
    public string TaskName { get; set; }
    public double TaskDuration { get; set; }
    public int TaskDelayFrequency { get; set; }
    public double DelaySum { get; set; }
    public double TaskMeanDelay { get; set; }
}