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

using System.Drawing.Printing;

namespace WeatherCalc
{
    using System;
    using System.Runtime.InteropServices;
    using System.Windows.Forms;

    public partial class UserGuideForm : Form
    {
        // Win32 API for RTF printing
        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left, Top, Right, Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct CHARRANGE
        {
            public int cpMin, cpMax;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct FORMATRANGE
        {
            public IntPtr hdc;
            public IntPtr hdcTarget;
            public RECT rc;
            public RECT rcPage;
            public CHARRANGE chrg;
        }

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

        private const uint EM_FORMATRANGE = 1081;  // WM_USER + 57
        private int _printingCharIndex = 0;

        public UserGuideForm()
        {
            InitializeComponent();
            string filePath = @"C:\WeatherFiles\WeatherNavigator\Docs\Weather Navigator User Guide r2.rtf";
            richTextBox1.LoadFile(filePath);
        }

        private void PrintGuideButton_Click(object sender, EventArgs e)
        {
            PrintDocument printDoc = new PrintDocument();
            printDoc.BeginPrint += PrintDoc_BeginPrint;
            printDoc.PrintPage += PrintDoc_PrintPage;

            printDialog1.Document = printDoc;

            if (printDialog1.ShowDialog() == DialogResult.OK)
            {
                printDoc.Print();
            }
        }

        private void PrintDoc_BeginPrint(object sender, System.Drawing.Printing.PrintEventArgs e)
        {
            _printingCharIndex = 0;
        }

        private void PrintDoc_PrintPage(object sender, System.Drawing.Printing.PrintPageEventArgs e)
        {
            // Create the FORMATRANGE structure
            FORMATRANGE fmtRange = new FORMATRANGE();
            fmtRange.chrg.cpMin = _printingCharIndex;
            fmtRange.chrg.cpMax = -1;  // -1 means "to the end"

            fmtRange.hdc = e.Graphics.GetHdc();
            fmtRange.hdcTarget = fmtRange.hdc;

            // Set the page bounds (convert from hundredths of inch to twips)
            fmtRange.rc.Left = e.MarginBounds.Left * 15;
            fmtRange.rc.Top = e.MarginBounds.Top * 15;
            fmtRange.rc.Right = e.MarginBounds.Right * 15;
            fmtRange.rc.Bottom = e.MarginBounds.Bottom * 15;

            fmtRange.rcPage.Left = 0;
            fmtRange.rcPage.Top = 0;
            fmtRange.rcPage.Right = e.PageBounds.Width * 15;
            fmtRange.rcPage.Bottom = e.PageBounds.Height * 15;

            // Allocate unmanaged memory for the structure
            IntPtr ptr = Marshal.AllocCoTaskMem(Marshal.SizeOf(fmtRange));
            Marshal.StructureToPtr(fmtRange, ptr, false);

            try
            {
                // Send the EM_FORMATRANGE message
                IntPtr result = SendMessage(richTextBox1.Handle, EM_FORMATRANGE, (IntPtr)1, ptr);
                _printingCharIndex = result.ToInt32();

                // More pages if character index advanced
                e.HasMorePages = (_printingCharIndex < richTextBox1.Text.Length);
            }
            finally
            {
                // Clean up
                SendMessage(richTextBox1.Handle, EM_FORMATRANGE, IntPtr.Zero, IntPtr.Zero);
                Marshal.FreeCoTaskMem(ptr);
                e.Graphics.ReleaseHdc(fmtRange.hdc);
            }
        }

        private void UserGuideForm_Load(object sender, EventArgs e)
        {

        }
    }
}
