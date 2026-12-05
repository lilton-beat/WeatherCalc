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
    partial class AnalysisRangeForm
    {
        private System.ComponentModel.IContainer components = null;
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.SingleDayButton = new System.Windows.Forms.RadioButton();
            this.TenDaysButton = new System.Windows.Forms.RadioButton();
            this.FullMonthButton = new System.Windows.Forms.RadioButton();
            this.StartAnalysisButton = new System.Windows.Forms.Button();
            this.CancelAnalysisButton = new System.Windows.Forms.Button();
            this.startListBox = new System.Windows.Forms.ListBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.finishListBox = new System.Windows.Forms.ListBox();
            this.backgroundWorker1 = new System.ComponentModel.BackgroundWorker();
            this.rangeReportCheckBox = new System.Windows.Forms.CheckBox();
            this.SuspendLayout();
            // 
            // SingleDayButton
            // 
            this.SingleDayButton.AutoSize = true;
            this.SingleDayButton.Location = new System.Drawing.Point(64, 44);
            this.SingleDayButton.Name = "SingleDayButton";
            this.SingleDayButton.Size = new System.Drawing.Size(388, 36);
            this.SingleDayButton.TabIndex = 0;
            this.SingleDayButton.TabStop = true;
            this.SingleDayButton.Text = "Same Start Date, All Years";
            this.SingleDayButton.UseVisualStyleBackColor = true;
            this.SingleDayButton.CheckedChanged += new System.EventHandler(this.SingleDayButton_CheckedChanged);
            // 
            // TenDaysButton
            // 
            this.TenDaysButton.AutoSize = true;
            this.TenDaysButton.Location = new System.Drawing.Point(64, 99);
            this.TenDaysButton.Name = "TenDaysButton";
            this.TenDaysButton.Size = new System.Drawing.Size(719, 36);
            this.TenDaysButton.TabIndex = 1;
            this.TenDaysButton.TabStop = true;
            this.TenDaysButton.Text = "Range of 10 Days Around Same Start Date, All Years";
            this.TenDaysButton.UseVisualStyleBackColor = true;
            this.TenDaysButton.CheckedChanged += new System.EventHandler(this.TenDaysButton_CheckedChanged);
            // 
            // FullMonthButton
            // 
            this.FullMonthButton.AutoSize = true;
            this.FullMonthButton.Location = new System.Drawing.Point(64, 156);
            this.FullMonthButton.Name = "FullMonthButton";
            this.FullMonthButton.Size = new System.Drawing.Size(313, 36);
            this.FullMonthButton.TabIndex = 2;
            this.FullMonthButton.TabStop = true;
            this.FullMonthButton.Text = "Full Month, All Years";
            this.FullMonthButton.UseVisualStyleBackColor = true;
            this.FullMonthButton.CheckedChanged += new System.EventHandler(this.FullMonthButton_CheckedChanged);
            // 
            // StartAnalysisButton
            // 
            this.StartAnalysisButton.Location = new System.Drawing.Point(1012, 1241);
            this.StartAnalysisButton.Name = "StartAnalysisButton";
            this.StartAnalysisButton.Size = new System.Drawing.Size(327, 70);
            this.StartAnalysisButton.TabIndex = 3;
            this.StartAnalysisButton.Text = "Start";
            this.StartAnalysisButton.UseVisualStyleBackColor = true;
            this.StartAnalysisButton.Click += new System.EventHandler(this.StartAnalysisButton_Click);
            // 
            // CancelAnalysisButton
            // 
            this.CancelAnalysisButton.Location = new System.Drawing.Point(1391, 1241);
            this.CancelAnalysisButton.Name = "CancelAnalysisButton";
            this.CancelAnalysisButton.Size = new System.Drawing.Size(315, 70);
            this.CancelAnalysisButton.TabIndex = 4;
            this.CancelAnalysisButton.Text = "Cancel";
            this.CancelAnalysisButton.UseVisualStyleBackColor = true;
            this.CancelAnalysisButton.Click += new System.EventHandler(this.CancelAnalysisButton_Click);
            // 
            // startListBox
            // 
            this.startListBox.Enabled = false;
            this.startListBox.FormattingEnabled = true;
            this.startListBox.ItemHeight = 31;
            this.startListBox.Location = new System.Drawing.Point(64, 379);
            this.startListBox.Name = "startListBox";
            this.startListBox.Size = new System.Drawing.Size(773, 810);
            this.startListBox.TabIndex = 5;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(58, 313);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(233, 32);
            this.label1.TabIndex = 6;
            this.label1.Text = "Range Start Task";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(927, 313);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(250, 32);
            this.label2.TabIndex = 7;
            this.label2.Text = "Range Finish Task";
            // 
            // finishListBox
            // 
            this.finishListBox.Enabled = false;
            this.finishListBox.FormattingEnabled = true;
            this.finishListBox.ItemHeight = 31;
            this.finishListBox.Location = new System.Drawing.Point(933, 379);
            this.finishListBox.Name = "finishListBox";
            this.finishListBox.Size = new System.Drawing.Size(773, 810);
            this.finishListBox.TabIndex = 8;
            // 
            // rangeReportCheckBox
            // 
            this.rangeReportCheckBox.AutoSize = true;
            this.rangeReportCheckBox.Location = new System.Drawing.Point(64, 238);
            this.rangeReportCheckBox.Name = "rangeReportCheckBox";
            this.rangeReportCheckBox.Size = new System.Drawing.Size(395, 36);
            this.rangeReportCheckBox.TabIndex = 9;
            this.rangeReportCheckBox.Text = "Include Task Range Report";
            this.rangeReportCheckBox.UseVisualStyleBackColor = true;
            this.rangeReportCheckBox.CheckStateChanged += new System.EventHandler(this.rangeReportCheckBox_CheckStateChanged);
            // 
            // AnalysisRangeForm
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(16F, 31F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1780, 1370);
            this.Controls.Add(this.rangeReportCheckBox);
            this.Controls.Add(this.finishListBox);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.startListBox);
            this.Controls.Add(this.CancelAnalysisButton);
            this.Controls.Add(this.StartAnalysisButton);
            this.Controls.Add(this.FullMonthButton);
            this.Controls.Add(this.TenDaysButton);
            this.Controls.Add(this.SingleDayButton);
            this.Name = "AnalysisRangeForm";
            this.Text = "Analysis Range";
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.RadioButton SingleDayButton;
        private System.Windows.Forms.RadioButton TenDaysButton;
        private System.Windows.Forms.RadioButton FullMonthButton;
        private System.Windows.Forms.Button StartAnalysisButton;
        private System.Windows.Forms.Button CancelAnalysisButton;
        private System.Windows.Forms.ListBox startListBox;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ListBox finishListBox;
        private System.ComponentModel.BackgroundWorker backgroundWorker1;
        private System.Windows.Forms.CheckBox rangeReportCheckBox;
    }
}