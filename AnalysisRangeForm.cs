using System;
using System.Diagnostics;
using System.Windows.Forms;
using MSP = Microsoft.Office.Interop.MSProject;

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

namespace WeatherCalc
{
    public partial class AnalysisRangeForm : Form
    {
        public int SelectedValue { get; private set; }
        public bool GenerateRangeReport => rangeReportCheckBox.Checked;

        // The two tasks chosen in the list boxes (null if nothing was selected)
        public MSP.Task  startTask { get;  private set; }
        public MSP.Task endTask { get; private set; }

        public AnalysisRangeForm()
        {
            InitializeComponent();
            SingleDayButton.Checked = true;
            SelectedValue = 0;
            // the default is list boxes greyed out until GenerateRangeReport == true
            startListBox.Enabled = false;
            finishListBox.Enabled = false;

        }

        // Use this one at runtime so the list boxes are filled
        public AnalysisRangeForm(MSP.Project project) : this()
        {
            PopulateTaskLists(project);

        }

        private void SingleDayButton_CheckedChanged(object sender, EventArgs e)
        {
            if (SingleDayButton.Checked) SelectedValue = 0;
        }

        private void TenDaysButton_CheckedChanged(object sender, EventArgs e)
        {
            if (TenDaysButton.Checked) SelectedValue = 1;
        }

        private void FullMonthButton_CheckedChanged(object sender, EventArgs e)
        {
            if (FullMonthButton.Checked) SelectedValue = 2;
        }

        private void CancelAnalysisButton_Click(object sender, EventArgs e)
        {
            DialogResult = DialogResult.Cancel;
            // close the form without performing any action
            Close();
        }

        private void StartAnalysisButton_Click(object sender, EventArgs e)
        {
            startTask = (startListBox.SelectedItem as TaskItem)?.Task;
            endTask = (finishListBox.SelectedItem as TaskItem)?.Task;

            if (rangeReportCheckBox.Checked &&
                !CheckValidTaskRange(startTask, endTask))
            {
                MessageBox.Show(
                    "Please select a valid range of tasks (start task must come before end task and both must be selected).",
                    "Invalid Task Range",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);

                return;
            }

            DialogResult = DialogResult.OK;
            Close();
        }

        private void PopulateTaskLists(MSP.Project project)
        {
            startListBox.SelectionMode = SelectionMode.One;
            finishListBox.SelectionMode = SelectionMode.One;

            startListBox.BeginUpdate();
            finishListBox.BeginUpdate();
            try
            {
                startListBox.Items.Clear();
                finishListBox.Items.Clear();       
                if (project == null)
                    return;

                foreach (MSP.Task task in project.Tasks)
                {
                    if (task == null)          // blank rows in Project come back as null
                        continue;

                    // Optional: skip summary tasks
                    // if (task.Summary) continue;

                    startListBox.Items.Add(new TaskItem(task));
                    finishListBox.Items.Add(new TaskItem(task));
                }
            }
            finally
            {
                startListBox.EndUpdate();
                finishListBox.EndUpdate();
            }
        }

        private class TaskItem
        {
            public MSP.Task Task { get; }
            private readonly string _text;

            public TaskItem(MSP.Task task)
            {
                Task = task;
                _text = $"{task.ID}: {task.Name}";
            }

            public override string ToString() => _text;
        }

        private void rangeReportCheckBox_CheckStateChanged(object sender, EventArgs e)
        {
            if (rangeReportCheckBox.Checked)
            {
                startListBox.Enabled = true;
                finishListBox.Enabled = true;
            }
            else
            {
                startListBox.Enabled = false;
                finishListBox.Enabled = false;
            }
        }

        private bool CheckValidTaskRange(MSP.Task startTask, MSP.Task endTask)
        {
            if (startTask == null || endTask == null)
                return false;
            if (startTask == endTask)
                return false;
            // Ensure that the start task comes before the end task in the project
            return startTask.ID < endTask.ID;
        }
    }
}
