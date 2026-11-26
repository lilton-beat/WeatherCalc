using System;
using System.Windows.Forms;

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
    public partial class ChartChooserForm : Form
    {
        public ChartChooserForm()
        {
            InitializeComponent();
        }

        public string startTextBoxValue
        {
            get { return startTextBox.Text; }
            set { startTextBox.Text = value; }
        }

        public string endTextBoxValue
        {
            get { return endTextBox.Text; }
            set { endTextBox.Text = value; }
        }

        private void CancelButton_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
            this.Close();
        }

        private void OKButton_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.OK;
            this.Close();
        }
    }
}
