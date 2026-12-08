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

using DocumentFormat.OpenXml.Presentation;
using Microsoft.Office.Interop.MSProject;
using MyCompany.WeatherNavigatorV2;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using MSP = Microsoft.Office.Interop.MSProject;

namespace WeatherCalc
{
    public partial class DownloadForm : Form
    {
        private MSP.Application msProjectApp;

        public String fileN = "ProjectX";
        public String North = "54.1";
        public String East = "1.1";
        public String StartD = "1950-01-01";
        public String EndD = "2022-12-31";
        public String saveDirectory = "dummyPlaceHolder";
        public List<String> CritL = new List<String>();

        private List<String> CriteriaList = new List<String>();

        public DownloadForm()
        {
            InitializeComponent();
            CriteriaListView.View = System.Windows.Forms.View.List;

            CriteriaList.Add("WaveH <= 1.5");
            CriteriaList.Add("WaveH <= 2.0");
            CriteriaList.Add("WaveH <= 2.5");
            CriteriaList.Add("WaveH <= 3.0");
            CriteriaList.Add("WaveH <= 3.5");

            ProjectField.Text = fileN;
            NorthingField.Text = North;
            EastingField.Text = East;
            StartField.Text = StartD;
            EndField.Text = EndD;
        }

        public DownloadForm(MSP.Application projectApp)
        {
            InitializeComponent();
            msProjectApp = projectApp;
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void CriteriaAddButton_Click(object sender, EventArgs e)
        {
            string text = textBox6.Text;

            if (string.IsNullOrWhiteSpace(text))
            {
                Debug.WriteLine("Criteria Edit Field is empty. Cannot add to CriteriaList.");
            }
            else
            {
                CriteriaListView.Items.Add(text);
            }
        }

        private void CriteriaDeleteButton_Click(object sender, EventArgs e)
        {
            if (CriteriaListView.Items.Count == 0)
            {
                Debug.WriteLine("Criteria List View is empty. Cannot perform operations.");
                return;
            }

            if (CriteriaListView.SelectedIndices.Count > 0)
            {
                int z = CriteriaListView.SelectedIndices[0];
                CriteriaListView.Items.RemoveAt(z);
            }
            else
            {
                Debug.WriteLine("No item selected to remove.");
            }
        }

        private async void GenerateByCPPButton_Click(object sender, EventArgs e)
        {
            // pass the project data back to the parent code

            OutputTextArea.Text = "";
            OutputTextArea.AppendText("Started processing...\n");
            GenerateByCPPButton.Enabled = false;

            fileN = ProjectField.Text;
            North = NorthingField.Text;
            East = EastingField.Text;
            StartD = StartField.Text;
            EndD = EndField.Text;

            DirectoryCreator dc = new DirectoryCreator();
            dc.CreateDirectory(fileN);
            string CPPSaveDirectory = dc.GetDirectoryName();

            // save the project data at CPPSaveDirectory for future reference...
            try
            {
                File.WriteAllLines(
                    @"C:\WeatherFiles\WeatherNavigator\ProjectData.txt",
                    new string[] { fileN, North, East, StartD, EndD });
            }
            catch (System.Exception ex)
            {
                MessageBox.Show("Error saving project data: " + ex.Message);
                GenerateByCPPButton.Enabled = true;
                return;
            }

            CritL = new List<string>();
            for (int i = 0; i < CriteriaListView.Items.Count; i++)
                CritL.Add(CriteriaListView.Items[i].Text);

            try
            {
                File.WriteAllLines(
                    @"C:\WeatherFiles\WeatherNavigator\ParamList.txt", CritL);
            }
            catch (System.Exception ex)
            {
                MessageBox.Show("Error saving param file: " + ex.Message);
                GenerateByCPPButton.Enabled = true;
                return;
            }

            var process = new Process();
            /*
            process.StartInfo.FileName =
                @"C:\Users\User\Documents\Embarcadero\Studio\Projects\Win64x\Debug\WeatherEngine2.exe";
            
            process.StartInfo.FileName =
                  @"C:\Users\User\Documents\Embarcadero\Studio\Projects\Win64x\Release\WeatherEngine2.exe";
            */
            process.StartInfo.FileName = @"C:\Users\User\Documents\Embarcadero\Studio\Projects\WeatherEngine\Win64x\Release\WeatherEngine2.exe";

            process.StartInfo.Arguments =
                $"\"{fileN}\" \"{North}\" \"{East}\" \"{StartD}\" \"{EndD}\" " +
                $"\"C:\\WeatherFiles\\WeatherNavigator\\ParamList.txt\"";
            process.StartInfo.UseShellExecute = false;
            process.StartInfo.CreateNoWindow = true;
            process.StartInfo.RedirectStandardOutput = true;
            process.StartInfo.RedirectStandardError = true;
            process.StartInfo.WorkingDirectory = Path.GetDirectoryName(process.StartInfo.FileName);

            var outputBuilder = new System.Text.StringBuilder();
            var errorBuilder = new System.Text.StringBuilder();

            process.OutputDataReceived += (proc, args) =>
            {
                if (args.Data != null)
                {
                    outputBuilder.AppendLine(args.Data);
                    OutputTextArea.Invoke((Action)(() => OutputTextArea.AppendText(args.Data + "\n")));
                }
            };

            process.ErrorDataReceived += (proc, args) =>
            {
                if (args.Data != null)
                {
                    errorBuilder.AppendLine(args.Data);
                    Debug.WriteLine($"[WeatherEngine ERROR] {args.Data}");
                }
            };

            process.Start();
            process.BeginOutputReadLine();
            process.BeginErrorReadLine();

            await System.Threading.Tasks.Task.Run(() => process.WaitForExit());

            string error = errorBuilder.ToString();
            if (process.ExitCode != 0 || error.Length > 0)
                MessageBox.Show("WeatherEngine error:\n" + error);

            GenerateByCPPButton.Enabled = true;

            // connect to the active MS Project instance and compile calendars based on the condition lists and expressions
            MSP.Application msProjectApp = (MSP.Application)Marshal.GetActiveObject("MSProject.Application");

            // Suspend MSP updates before importing
            msProjectApp.ScreenUpdating = false;
            msProjectApp.Calculation = PjCalculation.pjManual;

            //Capture the current project start date to restore it later
            DateTime originalStartDate = msProjectApp.ActiveProject.ProjectStart;

            // First get the OK file name list from "Calendar_Names.txt"
            string namesPath = System.IO.Path.Combine(CPPSaveDirectory, "Calendar_Names.txt");
            List<string> criteriaList = new List<string>(
                File.ReadAllLines(
                namesPath,
                System.Text.Encoding.UTF8));
            // OutputTextArea.AppendText("Calendar names read from Calendar_Names.txt:\n");
            foreach (string item in criteriaList)
            {
                OutputTextArea.AppendText(item + "\n");
            }
            try
            {
                foreach (string calendarName in criteriaList)
                {
                    string safeCalendarName = calendarName
                    .Replace("<=", "LE")
                    .Replace(">=", "GE")
                    .Replace("&&", "AND")
                    .Replace("||", "OR")
                    .Replace("<", "LT")
                    .Replace(">", "GT");
                    string xmlPath = System.IO.Path.Combine(CPPSaveDirectory, safeCalendarName + ".xml");

                    try
                    {
                        msProjectApp.FileOpenEx(
                            Name: xmlPath,
                            ReadOnly: false,
                            Merge: PjMergeType.pjAppend
                        );
                        OutputTextArea.Invoke((Action)(() => OutputTextArea.AppendText($"Inported calendar: {calendarName}\n")));
                    }
                    catch (System.Exception ex)
                    {
                        MessageBox.Show($"Error importing calendar {calendarName}:\n{ex.Message}");
                    }

                }
            }
            finally
            {
                // Always restore MSP updates even if something throws
                msProjectApp.ScreenUpdating = true;
                msProjectApp.Calculation = PjCalculation.pjAutomatic;
                // Restore the original project start date
                msProjectApp.ActiveProject.ProjectStart = originalStartDate;
            }

            OutputTextArea.Invoke((Action)(() => OutputTextArea.AppendText("Completed processing!\n")));
        }

        private void label6_Click(object sender, EventArgs e)
        {

        }

        private async void button1_Click(object sender, EventArgs e)
        {
            // this opens the C++ Builder parser checker
            var errorBuilder = new StringBuilder();

            using (var process = new Process())
            {
                process.StartInfo.FileName =
                    @"C:\Users\User\Documents\Embarcadero\Studio\Projects\Win64x\Release\ExpressionEditor.exe";
                process.StartInfo.Arguments = null;
                process.StartInfo.UseShellExecute = false;
                process.StartInfo.CreateNoWindow = true;
                process.StartInfo.RedirectStandardOutput = true;
                process.StartInfo.RedirectStandardError = true;
                process.StartInfo.WorkingDirectory = Path.GetDirectoryName(process.StartInfo.FileName);

                process.ErrorDataReceived += (s, args) =>
                {
                    if (!string.IsNullOrEmpty(args.Data))
                        errorBuilder.AppendLine(args.Data);
                };

                try
                {
                    process.Start();
                }
                catch (System.ComponentModel.Win32Exception ex)
                {
                    MessageBox.Show("Could not start ExpressionEditor.exe:\n" + ex.Message);
                    return;
                }

                process.BeginOutputReadLine();
                process.BeginErrorReadLine();

                await System.Threading.Tasks.Task.Run(() => process.WaitForExit());

                string error = errorBuilder.ToString();
                if (process.ExitCode != 0 || error.Length > 0)
                    MessageBox.Show("Function Library error:\n" + error);
            }
        }
    }
}
