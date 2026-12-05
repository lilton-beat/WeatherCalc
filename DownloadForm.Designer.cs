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
    partial class DownloadForm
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
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.ProjectField = new System.Windows.Forms.TextBox();
            this.NorthingField = new System.Windows.Forms.TextBox();
            this.EastingField = new System.Windows.Forms.TextBox();
            this.StartField = new System.Windows.Forms.TextBox();
            this.EndField = new System.Windows.Forms.TextBox();
            this.CriteriaListView = new System.Windows.Forms.ListView();
            this.textBox6 = new System.Windows.Forms.TextBox();
            this.CriteriaAddButton = new System.Windows.Forms.Button();
            this.CriteriaDeleteButton = new System.Windows.Forms.Button();
            this.OutputTextArea = new System.Windows.Forms.RichTextBox();
            this.GenerateByCPPButton = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(42, 63);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(225, 39);
            this.label1.TabIndex = 0;
            this.label1.Text = "Calendar Set:";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(57, 176);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(155, 39);
            this.label2.TabIndex = 1;
            this.label2.Text = "Northing:";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(72, 255);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(140, 39);
            this.label3.TabIndex = 2;
            this.label3.Text = "Easting:";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(526, 173);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(178, 39);
            this.label4.TabIndex = 3;
            this.label4.Text = "Start Date:";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(536, 258);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(168, 39);
            this.label5.TabIndex = 4;
            this.label5.Text = "End Date:";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(42, 354);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(351, 39);
            this.label6.TabIndex = 5;
            this.label6.Text = "Calendar Expressions";
            this.label6.Click += new System.EventHandler(this.label6_Click);
            // 
            // ProjectField
            // 
            this.ProjectField.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ProjectField.Location = new System.Drawing.Point(310, 57);
            this.ProjectField.Name = "ProjectField";
            this.ProjectField.Size = new System.Drawing.Size(656, 45);
            this.ProjectField.TabIndex = 6;
            // 
            // NorthingField
            // 
            this.NorthingField.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.NorthingField.Location = new System.Drawing.Point(237, 173);
            this.NorthingField.Name = "NorthingField";
            this.NorthingField.Size = new System.Drawing.Size(237, 45);
            this.NorthingField.TabIndex = 7;
            // 
            // EastingField
            // 
            this.EastingField.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.EastingField.Location = new System.Drawing.Point(237, 252);
            this.EastingField.Name = "EastingField";
            this.EastingField.Size = new System.Drawing.Size(237, 45);
            this.EastingField.TabIndex = 8;
            // 
            // StartField
            // 
            this.StartField.Enabled = false;
            this.StartField.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.StartField.Location = new System.Drawing.Point(729, 170);
            this.StartField.Name = "StartField";
            this.StartField.Size = new System.Drawing.Size(237, 45);
            this.StartField.TabIndex = 9;
            // 
            // EndField
            // 
            this.EndField.Enabled = false;
            this.EndField.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.EndField.Location = new System.Drawing.Point(729, 255);
            this.EndField.Name = "EndField";
            this.EndField.Size = new System.Drawing.Size(237, 45);
            this.EndField.TabIndex = 10;
            // 
            // CriteriaListView
            // 
            this.CriteriaListView.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CriteriaListView.HideSelection = false;
            this.CriteriaListView.Location = new System.Drawing.Point(42, 414);
            this.CriteriaListView.Name = "CriteriaListView";
            this.CriteriaListView.Size = new System.Drawing.Size(1053, 780);
            this.CriteriaListView.TabIndex = 11;
            this.CriteriaListView.UseCompatibleStateImageBehavior = false;
            this.CriteriaListView.View = System.Windows.Forms.View.List;
            // 
            // textBox6
            // 
            this.textBox6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox6.Location = new System.Drawing.Point(42, 1248);
            this.textBox6.Name = "textBox6";
            this.textBox6.Size = new System.Drawing.Size(1053, 45);
            this.textBox6.TabIndex = 12;
            // 
            // CriteriaAddButton
            // 
            this.CriteriaAddButton.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CriteriaAddButton.Location = new System.Drawing.Point(768, 1348);
            this.CriteriaAddButton.Name = "CriteriaAddButton";
            this.CriteriaAddButton.Size = new System.Drawing.Size(150, 81);
            this.CriteriaAddButton.TabIndex = 13;
            this.CriteriaAddButton.Text = "Add";
            this.CriteriaAddButton.UseVisualStyleBackColor = true;
            this.CriteriaAddButton.Click += new System.EventHandler(this.CriteriaAddButton_Click);
            // 
            // CriteriaDeleteButton
            // 
            this.CriteriaDeleteButton.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CriteriaDeleteButton.Location = new System.Drawing.Point(948, 1348);
            this.CriteriaDeleteButton.Name = "CriteriaDeleteButton";
            this.CriteriaDeleteButton.Size = new System.Drawing.Size(147, 81);
            this.CriteriaDeleteButton.TabIndex = 14;
            this.CriteriaDeleteButton.Text = "Delete";
            this.CriteriaDeleteButton.UseVisualStyleBackColor = true;
            this.CriteriaDeleteButton.Click += new System.EventHandler(this.CriteriaDeleteButton_Click);
            // 
            // OutputTextArea
            // 
            this.OutputTextArea.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OutputTextArea.Location = new System.Drawing.Point(1152, 57);
            this.OutputTextArea.Name = "OutputTextArea";
            this.OutputTextArea.Size = new System.Drawing.Size(896, 1236);
            this.OutputTextArea.TabIndex = 15;
            this.OutputTextArea.Text = "";
            // 
            // GenerateByCPPButton
            // 
            this.GenerateByCPPButton.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.900001F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GenerateByCPPButton.Location = new System.Drawing.Point(1405, 1348);
            this.GenerateByCPPButton.Name = "GenerateByCPPButton";
            this.GenerateByCPPButton.Size = new System.Drawing.Size(643, 81);
            this.GenerateByCPPButton.TabIndex = 19;
            this.GenerateByCPPButton.Text = "Generate Calendars";
            this.GenerateByCPPButton.UseVisualStyleBackColor = true;
            this.GenerateByCPPButton.Click += new System.EventHandler(this.GenerateByCPPButton_Click);
            // 
            // DownloadForm
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(16F, 31F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(2089, 1483);
            this.Controls.Add(this.GenerateByCPPButton);
            this.Controls.Add(this.OutputTextArea);
            this.Controls.Add(this.CriteriaDeleteButton);
            this.Controls.Add(this.CriteriaAddButton);
            this.Controls.Add(this.textBox6);
            this.Controls.Add(this.CriteriaListView);
            this.Controls.Add(this.EndField);
            this.Controls.Add(this.StartField);
            this.Controls.Add(this.EastingField);
            this.Controls.Add(this.NorthingField);
            this.Controls.Add(this.ProjectField);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Name = "DownloadForm";
            this.Text = "Calendar Input";
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox ProjectField;
        private System.Windows.Forms.TextBox NorthingField;
        private System.Windows.Forms.TextBox EastingField;
        private System.Windows.Forms.TextBox StartField;
        private System.Windows.Forms.TextBox EndField;
        private System.Windows.Forms.ListView CriteriaListView;
        private System.Windows.Forms.TextBox textBox6;
        private System.Windows.Forms.Button CriteriaAddButton;
        private System.Windows.Forms.Button CriteriaDeleteButton;
        private System.Windows.Forms.RichTextBox OutputTextArea;
        private System.Windows.Forms.Button GenerateByCPPButton;
    }
}