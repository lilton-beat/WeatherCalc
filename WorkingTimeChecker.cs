using System;
using System.Globalization;
using System.IO;
using System.Diagnostics;
using MSP = Microsoft.Office.Interop.MSProject;
using System.Collections.Generic;
using System.Windows.Forms;

namespace WeatherCalc
{
    internal sealed class WorkingTimeChecker
    {
        private readonly MSP.Application _projectApplication;
        private readonly MSP.Calendar _calendar;
        private readonly string _checkFile;

        private List<string> debugOutput = new List<string>();

        public WorkingTimeChecker(
            MSP.Application projectApplication,
            MSP.Calendar calendar,
            string checkFile)
        {
            if (projectApplication == null)
            {
                throw new ArgumentNullException("projectApplication");
            }

            if (calendar == null)
            {
                throw new ArgumentNullException("calendar");
            }

            if (string.IsNullOrWhiteSpace(checkFile))
            {
                throw new ArgumentNullException("checkFile");
            }

            if (!File.Exists(checkFile))
            {
                throw new FileNotFoundException(
                    "Weather check file not found.",
                    checkFile);
            }

            _projectApplication = projectApplication;
            _calendar = calendar;
            _checkFile = checkFile;
        }

        /// <summary>
        /// Checks every hourly row in the weather file against the Project calendar.
        /// </summary>
        public void CheckAllHours()
        {
            CheckWeatherFile(1);
        }

        /// <summary>
        /// Checks a sample of hourly rows in the weather file.
        /// For example, sampleEvery = 10 checks every tenth weather-data row.
        /// </summary>
        public void CheckSampledHours(int sampleEvery)
        {
            if (sampleEvery < 1)
            {
                throw new ArgumentOutOfRangeException("sampleEvery");
            }

            CheckWeatherFile(sampleEvery);
        }

        private void CheckWeatherFile(int sampleEvery)
        {
            int totalLines = 0;
            int weatherRowIndex = 0;
            int checkedRowCount = 0;
            int mismatchCount = 0;

            foreach (string line in File.ReadLines(_checkFile))
            {
                totalLines++;

                DateTime weatherTime;
                bool weatherSaysWorking;

                if (!TryParseWeatherRow(
                        line,
                        out weatherTime,
                        out weatherSaysWorking))
                {
                    continue;
                }

                weatherRowIndex++;

                if ((weatherRowIndex - 1) % sampleEvery != 0)
                {
                    continue;
                }

                double projectWorkingMinutes = GetWorkingMinutesForHour(weatherTime);

                bool projectSaysWorking =
                    IsWholeWorkingHour(projectWorkingMinutes);

                checkedRowCount++;

                if (projectSaysWorking != weatherSaysWorking)
                {
                    mismatchCount++;

                    debugOutput.Add(
                        string.Format(
                            "MISMATCH {0:yyyy-MM-dd HH:mm:ss}: " +
                            "Project calendar={1}, weather file={2}, " +
                            "Project working minutes={3}",
                            weatherTime,
                            projectSaysWorking ? "t" : "f",
                        weatherSaysWorking ? "t" : "f",
                        projectWorkingMinutes));
                }
            }

            debugOutput.Add(
                string.Format(
                    "Check file: {0}",
                    _checkFile));

            debugOutput.Add(
                string.Format(
                    "Total lines read: {0}",
                    totalLines));

            debugOutput.Add(
                string.Format(
                    "Weather data rows recognised: {0}",
                    weatherRowIndex));
            debugOutput.Add(
                string.Format(
                    "Hourly samples checked: {0}",
                    checkedRowCount));

            debugOutput.Add(
                string.Format(
                    "Mismatches found: {0}",
                    mismatchCount));
            if (weatherRowIndex == 0)
            {
                debugOutput.Add(
                    "WARNING: no weather rows were recognised. " +
                    "Check the file path, encoding, date format, and t/f column.");
            }
            // Output the debug informatoin to a message box
            MessageBox.Show(string.Join(Environment.NewLine, debugOutput), "Working Time Checker Results", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        /// <summary>
        /// Returns the number of working minutes Project reports for the
        /// full one-hour period beginning at the supplied hour.
        /// </summary>
        public double GetWorkingMinutesForHour(DateTime hour)
        {
            DateTime start = TruncateToHour(hour);
            DateTime end = start.AddHours(1);

            object result = _projectApplication.DateDifference(
                start,
                end,
                _calendar);

            if (result == null)
            {
                return 0;
            }

            return Convert.ToDouble(result, CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Determines whether Project regards the whole hour as working time.
        /// Your calendar generator uses whole-hour transitions, so a working
        /// hour must contain exactly 60 working minutes.
        /// </summary>
        public bool IsWholeWorkingHour(double workingMinutes)
        {
            return workingMinutes == 60;
        }

        /// <summary>
        /// Determines whether Project regards any part of the hour as working time.
        /// This is useful if you later allow partial-hour calendar shifts.
        /// </summary>
        public bool IsPartlyWorkingHour(double workingMinutes)
        {
            return workingMinutes > 0;
        }

        private static DateTime TruncateToHour(DateTime value)
        {
            return new DateTime(
                value.Year,
                value.Month,
                value.Day,
                value.Hour,
                0,
                0,
                value.Kind);
        }

        private static bool TryParseWeatherRow(
            string line,
            out DateTime weatherTime,
            out bool isWorkingTime)
        {
            weatherTime = DateTime.MinValue;
            isWorkingTime = false;

            if (string.IsNullOrWhiteSpace(line))
            {
                return false;
            }

            // Skip header, criterion, and other non-data lines.
            if (!char.IsDigit(line[0]))
            {
                return false;
            }

            string[] parts = line.Split(
                new[] { ' ', '\t' },
                StringSplitOptions.RemoveEmptyEntries);

            if (parts.Length < 2)
            {
                return false;
            }

            if (!DateTime.TryParse(
                    parts[0],
                    CultureInfo.InvariantCulture,
                    DateTimeStyles.None,
                    out weatherTime))
            {
                return false;
            }

            string flag = parts[1].Trim().ToLowerInvariant();

            if (flag == "t" || flag == "true")
            {
                isWorkingTime = true;
                return true;
            }

            if (flag == "f" || flag == "false")
            {
                isWorkingTime = false;
                return true;
            }

            return false;
        }

        public void ListCalendarExceptions()
        {
            debugOutput.Add(
                string.Format(
                    "Calendar: {0}",
                    _calendar.Name));

            int exceptionCount = 0;

            foreach (MSP.Exception exception in _calendar.Exceptions)
            {
                exceptionCount++;

                debugOutput.Add(
                    string.Format(
                        "Exception {0}:" +
                        " Name=[{1}]," +
                        " Start={2}," +
                        " Finish={3}," +
                        " Month={4}," +
                    " MonthDay={5}," +
                    " Period={6}," +
                    " Occurrences={7}",
                    exceptionCount,
                    exception.Name,
                    exception.Start,
                    exception.Finish,
                    exception.Month,
                    exception.MonthDay,
                    exception.Period,
                    exception.Occurrences));
            }

            debugOutput.Add(
                string.Format(
                    "Total calendar exceptions: {0}",
                    exceptionCount));
        }
    }
}

// sample calendar CB_PULL(WaveHX WindS)
// sample check_file C:\WeatherFiles\WeatherNavigator\WindFarm01\CheckFile2.txt

/*
usage
var checker = new WorkingTimeChecker(
    projectApplication,
    calendar,
    checkFilePath);

checker.CheckAllHours();

or

checker.CheckSampledHours(10);

or

DateTime hour = new DateTime(2026, 12, 5, 9, 0, 0);

double workingMinutes = checker.GetWorkingMinutesForHour(hour);
bool isWorkingHour = checker.IsWholeWorkingHour(workingMinutes);


 */