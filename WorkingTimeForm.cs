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

using Microsoft.Office.Interop.MSProject;
using System;
using System.Windows.Forms;

namespace WeatherCalc
{
    public partial class WorkingTimeForm : Form
    {
        private Calendar SelectedCalendar { get; set; }

        private DateTime StartDate { get; set; }

        private DateTime EndDate { get; set; }

        public WorkingTimeForm()
        {
            InitializeComponent();

            // Initialise the dates from the date pickers.
            StartDate = StartDatePicker.Value.Date;
            EndDate = EndDatePicker.Value.Date;

            LoadCalendars();
        }

        private void LoadCalendars()
        {
            CalendarPickerCombo.Items.Clear();

            CalendarPickerCombo.DisplayMember = "Name";

            var app = Globals.ThisAddIn.Application;
            Project project = app.ActiveProject;

            if (project == null)
                return;

            Calendars calendars = project.BaseCalendars;

            for (int i = 1; i <= calendars.Count; i++)
            {
                Calendar calendar = calendars[i];

                if (calendar != null)
                {
                    CalendarPickerCombo.Items.Add(calendar);
                }
            }

            if (CalendarPickerCombo.Items.Count > 0)
            {
                CalendarPickerCombo.SelectedIndex = 0;
            }
        }

        private void CalendarPickerCombo_SelectedIndexChanged(
            object sender,
            EventArgs e)
        {
            string selectedCalendarName =
                CalendarPickerCombo.SelectedItem?.ToString();

            if (string.IsNullOrWhiteSpace(selectedCalendarName))
            {
                SelectedCalendar = null;
                return;
            }

            var app = Globals.ThisAddIn.Application;

            Project project = app.ActiveProject;

            if (project == null)
            {
                SelectedCalendar = null;
                return;
            }

            Calendars calendars = project.BaseCalendars;

            for (int i = 1; i <= calendars.Count; i++)
            {
                Calendar calendar = calendars[i];

                if (calendar != null &&
                    string.Equals(
                        calendar.Name,
                        selectedCalendarName,
                        StringComparison.OrdinalIgnoreCase))
                {
                    SelectedCalendar = calendar;
                    return;
                }
            }

            SelectedCalendar = null;
        }

        private void StartDatePicker_ValueChanged(
            object sender,
            EventArgs e)
        {
            StartDate = StartDatePicker.Value.Date;
        }

        private void EndDatePicker_ValueChanged(
            object sender,
            EventArgs e)
        {
            EndDate = EndDatePicker.Value.Date;
        }

        private void GenerateTimesButton_Click(
            object sender,
            EventArgs e)
        {
            if (SelectedCalendar == null)
            {
                MessageBox.Show(
                    "Please select a calendar first.",
                    "Working Time Export",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);

                return;
            }

            if (StartDate.Date > EndDate.Date)
            {
                MessageBox.Show(
                    "The start date must be earlier than or equal to the end date.",
                    "Working Time Export",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);

                return;
            }
            /*
            try
            {
                MSP.Application msProjectApp = (MSP.Application)Marshal.GetActiveObject("MSProject.Application");
                dynamic app = msProjectApp;

                string result = app.Run(
                    "GetCalendarWorkingTimes",
                    StartDate,
                    EndDate,
                    SelectedCalendar.Name
                );

                richTextBox1.Clear();
                richTextBox1.Font = new Font("Consolas", 9F);

                string[] lines = result.Split(new[] { "\r\n" }, StringSplitOptions.None);

                richTextBox1.SelectionFont = new Font("Consolas", 9F, FontStyle.Bold);
                richTextBox1.AppendText(lines[0] + "\n");

                richTextBox1.SelectionFont = new Font("Consolas", 9F);
                for (int i = 1; i < lines.Length; i++)
                {
                    if (!string.IsNullOrEmpty(lines[i]))
                        richTextBox1.AppendText(lines[i] + "\n");
                }
            }
            catch (System.Exception ex)
            {
                string msg = ex.InnerException != null
                    ? ex.InnerException.Message
                    : ex.Message;

                richTextBox1.Clear();
                richTextBox1.SelectionFont = new Font("Consolas", 9F, FontStyle.Bold);
                richTextBox1.AppendText("Error: " + msg + "\n");
            }
            */

        }

        private void CancelButton_Click(
            object sender,
            EventArgs e)
        {
            Close();
        }

        private void CalendarPickerCombo_SelectedValueChanged(
            object sender,
            EventArgs e)
        {
            if (CalendarPickerCombo.SelectedIndex < 0)
            {
                SelectedCalendar = null;
                return;
            }

            SelectedCalendar =
                CalendarPickerCombo.SelectedItem as Calendar;
        }

        private void SaveButton_Click(object sender, EventArgs e)
        {
            using (SaveFileDialog saveFileDialog = new SaveFileDialog())
            {
                saveFileDialog.Filter =
                    "Text files (*.txt)|*.txt|All files (*.*)|*.*";

                saveFileDialog.Title =
                    "Save Working Time Export";

                saveFileDialog.DefaultExt = "txt";
                saveFileDialog.AddExtension = true;

                if (saveFileDialog.ShowDialog() != DialogResult.OK)
                    return;

                try
                {
                    // change this to save the contents of the richTextBox1 to the selected file
                    System.IO.File.WriteAllText(saveFileDialog.FileName, richTextBox1.Text);
                    MessageBox.Show(
                        "Working time report completed successfully.",
                        "Working Time Report",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                catch (System.Exception ex)
                {
                    MessageBox.Show(
                        "The working time report save failed.\r\n\r\n" +
                        ex.Message,
                        "Working Time Report",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
            }

        }
    }
}




