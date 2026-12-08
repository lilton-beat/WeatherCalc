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

using Microsoft.Office.Tools.Ribbon;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Windows.Forms;
using MSP = Microsoft.Office.Interop.MSProject;

namespace WeatherCalc
{
    public partial class WeatherNavigator
    {
        // keep the project data for later
        private string ref_fileN { get; set; } = string.Empty;
        private string ref_Northing { get; set; } = string.Empty;
        private string ref_Easting { get; set; } = string.Empty;
        private string ref_StartD { get; set; } = string.Empty;
        private string ref_EndD { get; set; } = string.Empty;
        private string ref_outputDirectory = string.Empty;
        private List<string> ref_Calendar_Names;

            MSP.Application projectApp = null;
            MSP.Project currentProject = null;

        private void WeatherNavigator_Load(object sender, RibbonUIEventArgs e)
        {

        }

        // async removed from the call below...
        private void Generate_Click(object sender, RibbonControlEventArgs e)
        {
            int rangeSelector;
            bool generateRangeReport = false;
            MSP.Task startTask;
            MSP.Task endTask;

            // Create a reference to the active project
            projectApp = (MSP.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("MSProject.Application");
            currentProject = projectApp.ActiveProject;

            using (AnalysisRangeForm rangeForm = new AnalysisRangeForm(currentProject))
            {
                if (rangeForm.ShowDialog() != DialogResult.OK)
                {
                    MessageBox.Show("Analysis cancelled.");
                    return;
                }
                generateRangeReport = rangeForm.GenerateRangeReport;
                rangeSelector = rangeForm.SelectedValue;
                startTask = rangeForm.startTask;
                endTask = rangeForm.endTask;
            }

            const string path = @"C:\WeatherFiles\WeatherNavigator\ProjectData.txt";

            if (!File.Exists(path))
            {
                MessageBox.Show("Project data file not found:\n" + path);
                return;
            }

            string[] projectData = File.ReadAllLines(path, System.Text.Encoding.UTF8);

            if (projectData.Length < 3)
            {
                MessageBox.Show("ProjectData.txt should contain at least 3 lines.");
                return;
            }

            var compiler = new ImpactReportCompiler();
            compiler.Compile(projectApp, currentProject, projectData[0], projectData[1], projectData[2], rangeSelector, startTask, endTask, generateRangeReport);
        }

        private void button1_Click(object sender, RibbonControlEventArgs e)
        {
            DownloadForm form = new DownloadForm();
            form.ShowDialog();

            // get the Project data
            ref_fileN = form.fileN;
            ref_Northing = form.North;
            ref_Easting = form.East;
            ref_StartD = form.StartD;
            ref_EndD = form.EndD;
            ref_outputDirectory = Path.Combine("C:\\WeatherFiles\\WeatherNavigator", ref_fileN);
            ref_Calendar_Names = form.CritL;
        }

        private async void ExpressionButton_Click(object sender, RibbonControlEventArgs e)
        {
            // this opens the C++ Builder Function Library app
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

        // A modified DetailButton_Click signature to receive
        // the correct path and date range for my data
        private void DetailButton_Click(object sender, RibbonControlEventArgs e)
        {                                  
            DateTime start = Globals.ThisAddIn.Application.ActiveProject.Start;
            DateTime end = Globals.ThisAddIn.Application.ActiveProject.Finish;

            using (ChartChooserForm chooserForm = new ChartChooserForm())
            {
                chooserForm.startTextBoxValue = start.ToString("yyyy-MM-dd");
                chooserForm.endTextBoxValue = end.ToString("yyyy-MM-dd");
                chooserForm.ShowDialog();

                if (chooserForm.DialogResult == DialogResult.OK)
                {
                    if (!DateTime.TryParse(chooserForm.startTextBoxValue, out start) ||
                        !DateTime.TryParse(chooserForm.endTextBoxValue, out end))
                    {
                        MessageBox.Show("Invalid date format. Please enter dates as YYYY-MM-DD (e.g., 2024-12-25)");
                        return;
                    }

                    // Chart drawing code MOVE HERE
                    List<string> projectData = new List<string>(File.ReadAllLines(@"C:\WeatherFiles\WeatherNavigator\ProjectData.txt", System.Text.Encoding.UTF8));
                    string dir = projectData[0];
                    string path = $@"C:\WeatherFiles\WeatherNavigator\{dir}\CheckFile_0.txt";

                    if (File.Exists(path))
                    {
                        ScottWaveChart.PlotWavesFromFile(path, start, end);
                        ScottWindChart.PlotWindsFromFile(path, start, end);

                        string wavePlotPath2 = $@"C:\WeatherFiles\WeatherNavigator\{dir}\CheckFile_0_WavePlot.png";
                        string windPlotPath2 = $@"C:\WeatherFiles\WeatherNavigator\{dir}\CheckFile_0_WindPlot.png";

                        if (File.Exists(wavePlotPath2))
                        {
                            Process.Start(new ProcessStartInfo(wavePlotPath2) { UseShellExecute = true });
                        }
                        else
                        {
                            MessageBox.Show($"Wave plot not found: {wavePlotPath2}");
                        }

                        if (File.Exists(windPlotPath2))
                        {
                            Process.Start(new ProcessStartInfo(windPlotPath2) { UseShellExecute = true });
                        }
                        else
                        {
                            MessageBox.Show($"Wind plot not found: {windPlotPath2}");
                        }
                    }
                    else
                    {
                        MessageBox.Show($"File not found: {path}");
                    }
                }
                else
                {
                    return;  // User cancelled
                }
            }
        }

        private void GuideButton_Click(object sender, RibbonControlEventArgs e)
        {
            // open the UserGuideForm
            //UserGuideForm guideForm = new UserGuideForm();
            //guideForm.Show();
            string guideFilePath = @"C:\WeatherFiles\WeatherNavigator\Docs\Weather Navigator User Guide r5.pdf";
            ImpactReportCompiler.ShowPdfFile(guideFilePath);
        }

        private void CheckButton_Click(object sender, RibbonControlEventArgs e)
        {
            Debug.WriteLine("CheckButton_Click called.");
            projectApp = (MSP.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("MSProject.Application");
            currentProject = projectApp.ActiveProject;
            String calendarName = "WaveH LE 2.5";
            // get the calendar by name
            MSP.Calendar calendar = null;
            foreach (MSP.Calendar cal in currentProject.BaseCalendars)
            {
                // print calendar name to console
                Debug.WriteLine("Calendar " + cal.Name);
                if (cal.Name == calendarName)
                {
                    calendar = cal;
                    Debug.WriteLine("Found calendar: " + cal.Name);
                    break;
                }
            }

            var checker = new WorkingTimeChecker(
                projectApp,
                calendar,
                @"C:\WeatherFiles\WeatherNavigator\TestLeapYears\CheckFile_0.txt");

            //checker.ListCalendarExceptions();
            checker.CheckAllHours();
        }
    }
}
