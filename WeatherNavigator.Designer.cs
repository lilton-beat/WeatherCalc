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
    partial class WeatherNavigator : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        private System.ComponentModel.IContainer components = null;
        public WeatherNavigator()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(WeatherNavigator));
            this.WeatherN = this.Factory.CreateRibbonTab();
            this.ButtonGroup = this.Factory.CreateRibbonGroup();
            this.CalendarButton = this.Factory.CreateRibbonButton();
            this.Generate = this.Factory.CreateRibbonButton();
            this.LibraryButton = this.Factory.CreateRibbonButton();
            this.WeatherChartsButton = this.Factory.CreateRibbonButton();
            this.GuideButton = this.Factory.CreateRibbonButton();
            this.CheckButton = this.Factory.CreateRibbonButton();
            this.WeatherN.SuspendLayout();
            this.ButtonGroup.SuspendLayout();
            this.SuspendLayout();
            // 
            // WeatherN
            // 
            this.WeatherN.Groups.Add(this.ButtonGroup);
            this.WeatherN.Label = "Weather Navigator";
            this.WeatherN.Name = "WeatherN";
            // 
            // ButtonGroup
            // 
            this.ButtonGroup.Items.Add(this.CalendarButton);
            this.ButtonGroup.Items.Add(this.Generate);
            this.ButtonGroup.Items.Add(this.LibraryButton);
            this.ButtonGroup.Items.Add(this.WeatherChartsButton);
            this.ButtonGroup.Items.Add(this.GuideButton);
            this.ButtonGroup.Items.Add(this.CheckButton);
            this.ButtonGroup.Label = "Actions";
            this.ButtonGroup.Name = "ButtonGroup";
            // 
            // CalendarButton
            // 
            this.CalendarButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.CalendarButton.Image = ((System.Drawing.Image)(resources.GetObject("CalendarButton.Image")));
            this.CalendarButton.Label = "Generate Calendars";
            this.CalendarButton.Name = "CalendarButton";
            this.CalendarButton.ShowImage = true;
            this.CalendarButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.button1_Click);
            // 
            // Generate
            // 
            this.Generate.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.Generate.Image = ((System.Drawing.Image)(resources.GetObject("Generate.Image")));
            this.Generate.Label = "Generate Impact Report";
            this.Generate.Name = "Generate";
            this.Generate.ShowImage = true;
            this.Generate.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.Generate_Click);
            // 
            // LibraryButton
            // 
            this.LibraryButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.LibraryButton.Image = ((System.Drawing.Image)(resources.GetObject("LibraryButton.Image")));
            this.LibraryButton.Label = "Function Library";
            this.LibraryButton.Name = "LibraryButton";
            this.LibraryButton.ShowImage = true;
            this.LibraryButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ExpressionButton_Click);
            // 
            // WeatherChartsButton
            // 
            this.WeatherChartsButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.WeatherChartsButton.Image = ((System.Drawing.Image)(resources.GetObject("WeatherChartsButton.Image")));
            this.WeatherChartsButton.Label = "Weather Charts";
            this.WeatherChartsButton.Name = "WeatherChartsButton";
            this.WeatherChartsButton.ShowImage = true;
            this.WeatherChartsButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.DetailButton_Click);
            // 
            // GuideButton
            // 
            this.GuideButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.GuideButton.Image = ((System.Drawing.Image)(resources.GetObject("GuideButton.Image")));
            this.GuideButton.Label = "  User     Guide  ";
            this.GuideButton.Name = "GuideButton";
            this.GuideButton.ShowImage = true;
            this.GuideButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.GuideButton_Click);
            // 
            // CheckButton
            // 
            this.CheckButton.Label = "Check Calendar";
            this.CheckButton.Name = "CheckButton";
            this.CheckButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.CheckButton_Click);
            // 
            // WeatherNavigator
            // 
            this.Name = "WeatherNavigator";
            this.RibbonType = "Microsoft.Project.Project";
            this.Tabs.Add(this.WeatherN);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.WeatherNavigator_Load);
            this.WeatherN.ResumeLayout(false);
            this.WeatherN.PerformLayout();
            this.ButtonGroup.ResumeLayout(false);
            this.ButtonGroup.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private Microsoft.Office.Tools.Ribbon.RibbonTab WeatherN;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup ButtonGroup;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton Generate;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton CalendarButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton LibraryButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton WeatherChartsButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton GuideButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton CheckButton;
    }

    partial class ThisRibbonCollection
    {
        internal WeatherNavigator WeatherNavigator
        {
            get { return this.GetRibbon<WeatherNavigator>(); }
        }
    }
}
