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
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using MigraDoc.DocumentObjectModel;
using MigraDoc.Rendering;
using PdfSharp.Fonts;
using MSP = Microsoft.Office.Interop.MSProject; 

public class DelayRecords
{
    public List<TaskRecord> extendedTaskList { get; } = new List<TaskRecord>();
    public List<TaskRecord> delayedWindowTaskList { get; } = new List<TaskRecord>();

    // ------------------------------------------------------------------
    // Gate task helpers
    // ------------------------------------------------------------------

    // Whole-word match, so names such as "Aggregate" or "Navigate" are not treated as gates
    private static readonly Regex GateWord =
        new Regex(@"\bgate\b", RegexOptions.IgnoreCase);

    private static readonly Regex GateSuffix =
        new Regex(@"\s*[-–—:]*\s*gate\s*$", RegexOptions.IgnoreCase);

    private static bool IsGateTask(string name) =>
        name != null && GateWord.IsMatch(name);

    private static string StripGateSuffix(string name) =>
        GateSuffix.Replace(name ?? "", "").Trim();

    // Builds a lookup of base task name -> gate task, in a single pass over the tasks.
    // The first gate found for a given name wins.
    private static Dictionary<string, MSP.Task> BuildGateLookup(MSP.Tasks tasks)
    {
        var lookup = new Dictionary<string, MSP.Task>(StringComparer.OrdinalIgnoreCase);

        foreach (MSP.Task t in tasks)
        {
            if (t == null || !IsGateTask(t.Name))
                continue;

            string key = StripGateSuffix(t.Name);
            if (!lookup.ContainsKey(key))
                lookup[key] = t;
        }

        return lookup;
    }

    private static MSP.Task FindGate(Dictionary<string, MSP.Task> lookup, MSP.Task task)
    {
        if (task == null || IsGateTask(task.Name))
            return null;

        lookup.TryGetValue((task.Name ?? "").Trim(), out MSP.Task gate);
        return gate;
    }

    // ------------------------------------------------------------------
    // List set-up
    // ------------------------------------------------------------------

    public void SetUpFullDelayLists(MSP.Tasks tasks)
    {
        if (tasks == null)
            return;

        var gateLookup = BuildGateLookup(tasks);

        foreach (MSP.Task task in tasks)
        {
            if (task == null) continue;

            // Tasks with an associated gate are represented by the gate only
            if (FindGate(gateLookup, task) != null)
                continue;

            AddTask(task);
        }
    }

    public void SetUpRangeDelayLists(MSP.Tasks tasks, MSP.Task startTask, MSP.Task finishTask)
    {
        if (tasks == null || startTask == null || finishTask == null)
            return;

        // Built from all tasks: a gate may lie outside the range
        var gateLookup = BuildGateLookup(tasks);

        foreach (MSP.Task task in tasks)
        {
            if (task == null) continue;

            if (task.ID < startTask.ID || task.ID > finishTask.ID)
                continue;

            MSP.Task gate = FindGate(gateLookup, task);
            if (gate != null)
            {
                AddTask(gate);   // AddTask de-duplicates
                continue;
            }

            AddTask(task);
        }
    }

    public void AddTask(MSP.Task task)
    {
        if (task == null || task.Calendar == "None")
            return;

        bool isGate = IsGateTask(task.Name);
        var targetList = isGate ? delayedWindowTaskList : extendedTaskList;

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

    // ------------------------------------------------------------------
    // Updating delay statistics
    // ------------------------------------------------------------------

    private void UpdateExtendedTask(MSP.Task task)
    {
        var record = extendedTaskList.FirstOrDefault(r => r.TaskUniqueId == task.UniqueID);
        if (record == null)
            return;

        DateTime taskStart = task.Start;
        DateTime taskFinish = task.Finish;

        // get how long the task has been extended by
        double elapsedHours = (taskFinish - taskStart).TotalHours;

        // get how long the task has been delayed in starting after the predecessor tasks have finished
        DateTime? latestFinish = GetLatestPredecessorFinish(task);
        if (latestFinish.HasValue)
            elapsedHours += (taskStart - latestFinish.Value).TotalHours;

        double delay = elapsedHours - record.TaskDuration;

        if (Math.Abs(delay) > 0.01)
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

        DateTime gateStart = gate.Start;

        // get how long the task has been delayed in starting after the predecessor tasks have finished
        // this is the delay until a suitable period of working weather is available
        // in this case the task will not be split as it is windowed
        DateTime? latestFinish = GetLatestPredecessorFinish(gate);
        if (!latestFinish.HasValue)
            return;

        double elapsedHours = (gateStart - latestFinish.Value).TotalHours;

        if (elapsedHours > 0)
        {
            record.TaskDelayFrequency++;
            record.DelaySum += elapsedHours;
            record.TaskMeanDelay = record.DelaySum / record.TaskDelayFrequency;
        }
    }

    public void UpdateTask(MSP.Task task)
    {
        if (task == null)
            return;

        if (IsGateTask(task.Name))
            UpdateDelayedWindowTaskList(task);
        else
            UpdateExtendedTask(task);
    }

    public void UpdateAllDelayRecords(MSP.Tasks tasks)
    {
        if (tasks == null)
            return;

        foreach (MSP.Task task in tasks)
        {
            UpdateTask(task);
        }
    }

    public void UpdateAllRangeDelayRecords(IEnumerable<MSP.Task> tasks, MSP.Task startTask, MSP.Task finishTask)
    {
        if (tasks == null || startTask == null || finishTask == null)
            return;

        foreach (MSP.Task task in tasks)
        {
            if (task == null)
                continue;

            bool inRange = task.ID >= startTask.ID && task.ID <= finishTask.ID;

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

    // ------------------------------------------------------------------
    // Subsets
    // ------------------------------------------------------------------

    public DelayRecords CreateDelayRecordsSubset(
        DelayRecords dr, MSP.Tasks tasks, MSP.Task startTask, MSP.Task finishTask)
    {
        if (dr == null || tasks == null || startTask == null || finishTask == null)
            return null;

        // Names of all non-gate tasks inside the range (including those represented by a gate)
        var namesInRange = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (MSP.Task t in tasks)
        {
            if (t == null || IsGateTask(t.Name)) continue;
            if (t.ID >= startTask.ID && t.ID <= finishTask.ID)
                namesInRange.Add((t.Name ?? "").Trim());
        }

        var subset = new DelayRecords();

        foreach (var rec in dr.extendedTaskList)
        {
            if (rec.TaskId >= startTask.ID && rec.TaskId <= finishTask.ID)
                subset.extendedTaskList.Add(rec);
        }

        foreach (var rec in dr.delayedWindowTaskList)
        {
            bool gateInRange = rec.TaskId >= startTask.ID && rec.TaskId <= finishTask.ID;
            bool taskInRange = namesInRange.Contains(StripGateSuffix(rec.TaskName));

            if (gateInRange || taskInRange)
                subset.delayedWindowTaskList.Add(rec);
        }

        return subset;
    }

    // ------------------------------------------------------------------
    // Text output
    // ------------------------------------------------------------------

    public void SaveToFile(string FP)
    {
        if (string.IsNullOrEmpty(FP))
            return;

        try
        {
            using (StreamWriter writer = new StreamWriter(FP, false, System.Text.Encoding.UTF8))
            {
                WriteSection(writer, "EXTENDED TASKS", extendedTaskList, requireDuration: true);
                writer.WriteLine();
                // Gates may be zero-duration milestones, so duration is not required here
                WriteSection(writer, "DELAYED WINDOW TASKS (GATES)", delayedWindowTaskList, requireDuration: false);
            }
        }
        catch (System.Exception ex)
        {
            Debug.WriteLine($"Error writing to file: {ex.Message}");
        }
    }

    private void WriteSection(StreamWriter writer, string title, List<TaskRecord> tasks, bool requireDuration)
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
            if (task.TaskDelayFrequency == 0)
                continue;
            if (requireDuration && task.TaskDuration == 0)
                continue;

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

    // ------------------------------------------------------------------
    // PDF output
    // ------------------------------------------------------------------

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

    public Document CreateDocument()
    {
        if (!GlobalFontSettings.UseWindowsFontsUnderWindows)
            GlobalFontSettings.UseWindowsFontsUnderWindows = true;

        var document = new Document();

        var normal = document.Styles[StyleNames.Normal];
        normal.Font.Name = "Arial";
        normal.Font.Size = 10;

        var section = document.AddSection();
        section.PageSetup.PageFormat = PageFormat.A4;
        section.PageSetup.LeftMargin = Unit.FromCentimeter(1.5);
        section.PageSetup.RightMargin = Unit.FromCentimeter(1.5);
        section.PageSetup.TopMargin = Unit.FromCentimeter(1.5);
        section.PageSetup.BottomMargin = Unit.FromCentimeter(1.5);

        AddTaskSection(section, "EXTENDED/DELAYED TASKS", extendedTaskList, 0, requireDuration: true);
        AddTaskSection(section, "DELAYED (WINDOWED) TASKS", delayedWindowTaskList, 16, requireDuration: false);

        // Notes block
        AddNote(section, "", 16);
        AddNote(section, "Durations and delays are measured in hours");
        AddNote(section, "Extended/delayed tasks are those delayed in starting and/or split as required to suit available working weather");
        AddNote(section, "Delayed (windowed) tasks are those delayed until a suitable period of working weather is available for it to be completed without being split; if that period is long enough, further windowed tasks will be completed in continuity");
        AddNote(section, "Tasks are sorted by frequency x mean delay. Tasks with zero delay are excluded.");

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
        double spaceBefore,
        bool requireDuration)
    {
        const double contentWidthCm = 21.0 - 3.0;

        var rows = tasks
            .Where(task => task.TaskDelayFrequency != 0 && (!requireDuration || task.TaskDuration != 0))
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