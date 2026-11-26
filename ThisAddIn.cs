using PdfSharp.Fonts;
using System;
using System.Collections.Generic;
using System.Linq;
using MSP = Microsoft.Office.Interop.MSProject;
using WinForms = System.Windows.Forms;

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
    public partial class ThisAddIn
    {
        private bool _isUpdating = false;      // true only while OUR code is making changes
        private bool _gateChangePending = false;
        private WinForms.Timer _gateTimer;     // using WinForms = System.Windows.Forms;

        //private int _pendingTaskUid;
        //private string _pendingCalendar;
        private readonly ImpactReportCompiler _compiler = new ImpactReportCompiler();
        private readonly Dictionary<int, string> _pendingPreviousCalendars = new Dictionary<int, string>();

        private readonly Dictionary<int, string> _pendingGateChanges =
    new Dictionary<int, string>();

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

        private void Application_ProjectBeforeTaskChange(
            MSP.Task tsk,
            MSP.PjField Field,
            object NewVal,
            ref bool Cancel)
        {
            if (_isUpdating || tsk == null)
                return;

            if (Field != MSP.PjField.pjTaskCalendar)
                return;

            // Read the old value here, before Project applies the edit
            string previousCalendar = tsk.Calendar ?? "";
            string newCalendar = NewVal?.ToString() ?? "";

            Log($"Calendar changing on task UID={tsk.UniqueID}: '{previousCalendar}' -> '{newCalendar}'");

            RecordGateChange(tsk.UniqueID, previousCalendar, newCalendar);
        }
        private void RecordGateChange(int taskUid, string previousCalendar, string newCalendar)
        {
            if (_isUpdating)
                return;

            if (!_pendingPreviousCalendars.ContainsKey(taskUid))
                _pendingPreviousCalendars[taskUid] = previousCalendar;

            _pendingGateChanges[taskUid] = newCalendar;
            _gateChangePending = true;

            _gateTimer.Stop();
            _gateTimer.Start();
        }

        private void GateTimer_Tick(object sender, EventArgs e)
        {
            _gateTimer.Stop();

            if (!_gateChangePending)
                return;

            _gateChangePending = false;

            MSP.Project project = Application.ActiveProject;
            if (project == null)
            {
                _pendingGateChanges.Clear();
                _pendingPreviousCalendars.Clear();
                return;
            }

            _isUpdating = true;

            try
            {
                // Snapshot the keys so the loop is safe if the dictionary changes
                foreach (var change in _pendingGateChanges.ToList())
                {
                    string previousCalendar;
                    _pendingPreviousCalendars.TryGetValue(change.Key, out previousCalendar);

                    Log($"Reconciling gate for task UID={change.Key}, previous='{previousCalendar}', new='{change.Value}'");

                    try
                    {
                        _compiler.ProcessGates(
                            Application,
                            project,
                            change.Key,
                            change.Value,
                            previousCalendar);
                    }
                    catch (System.Exception ex)
                    {
                        Log($"Gate reconciliation failed for UID={change.Key}: {ex}");
                    }
                }

                Log($"Gate reconciliation complete. Processed {_pendingGateChanges.Count} task(s).");
            }
            catch (System.Exception ex)
            {
                Log("Gate reconciliation THREW: " + ex);
            }
            finally
            {
                _pendingGateChanges.Clear();
                _pendingPreviousCalendars.Clear();
                _isUpdating = false;
            }
        }

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            // Ensure PDFSharp uses Windows fonts for better compatibility with MS Project.
            GlobalFontSettings.UseWindowsFontsUnderWindows = true;            

            _gateTimer = new WinForms.Timer { Interval = 300 };
            _gateTimer.Tick += GateTimer_Tick;
            Application.ProjectBeforeTaskChange += Application_ProjectBeforeTaskChange;
        }


        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            Application.ProjectBeforeTaskChange -= Application_ProjectBeforeTaskChange;

            if (_gateTimer != null)
            {
                _gateTimer.Stop();
                _gateTimer.Tick -= GateTimer_Tick;
                _gateTimer.Dispose();
                _gateTimer = null;
            }

            _pendingGateChanges.Clear();
            _gateChangePending = false;
        }

        #region VSTO generated code
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        #endregion
    }
}


