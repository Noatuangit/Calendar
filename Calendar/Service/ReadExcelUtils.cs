using System.Collections;
using System.Drawing;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Range = Aspose.Cells.Range;

namespace Calendar;

public static class ReadExcelUtils
{
    private static string NAMECALENDAR = "Calendar";
    private static int ALLOWANCE = 20000;
    private static Color CHANGELOCATION = Color.YellowGreen;
    private static Color NOTUSE = Color.Yellow;
    private static Color BREAKSHIFT = Color.LightBlue;
    static MLogger _logger = MLogger.GetInstance();

    public static (string filePath, List<Registration> registrations) ReadFileCalendar(string path,
        List<Employee> employees, DateTime? startDate, DateTime? endDate)
    {
        var result = new List<Registration>();
        var pathFileRead = "";
        foreach (var pathFile in Directory.GetFiles(path, "*.xls*", SearchOption.TopDirectoryOnly))
        {
            _logger.Info($"Begin read file path {pathFile}");
            var workbook = new Workbook(pathFile);
            foreach (var worksheet in workbook.Worksheets)
            {
                var position = new Dictionary<int, ShiftTime>();
                if (worksheet.Name.StartsWith(NAMECALENDAR) && IsCalendarNeedRead(worksheet, startDate, endDate))
                {
                    foreach (Row row in worksheet.Cells.Rows)
                    {
                        if (row.Index == 0) continue;
                        if (!position.Any())
                        {
                            foreach (Cell cell in row)
                            {
                                if (string.IsNullOrEmpty(cell.StringValue)) continue;
                                var day = cell.StringValue.Split('(')[0].Trim();
                                var dayTime = GetTimeInSheet(worksheet.Name).GetTime(day);
                                position.TryAdd(cell.Column, new ShiftTime
                                {
                                    Weekday = day,
                                    DateWork = dayTime
                                });
                            }
                        }
                        else
                        {
                            foreach (Cell cell in row)
                            {
                                try
                                {
                                    if (cell.Column < 2) continue;
                                    if (GetMergedValue(worksheet, cell)
                                        .EqualsIgnoreCase("Lịch đăng kí toàn bộ nhân viên")) goto EndLoop;
                                    var location = GetMergedValue(worksheet, row[0]);
                                    var shift = GetMergedValue(worksheet, row[1]);
                                    var registration = new Registration();
                                    registration.DateWorked = position[cell.Column].DateWork;
                                    if (registration.DateWorked < startDate || registration.DateWorked > endDate)
                                        continue;
                                    var employee = GetEmployeeByName(cell.StringValue, employees, location);
                                    if (employee == null) continue;
                                    registration.Location = location;
                                    registration.Shift = shift;
                                    registration.Name = employee.Name;
                                    registration.ID = employee.ID;
                                    registration.Weekday = position[cell.Column].Weekday;
                                    registration.StartTime = GetTimeWork(cell.StringValue, registration.DateWorked);
                                    registration.EndTime = GetTimeWork(cell.StringValue, registration.DateWorked,
                                        isBegin: false);
                                    result.Add(registration);
                                }
                                catch (Exception e)
                                {
                                    _logger.Error(
                                        $"Error when execute ReadFileCalendar, file path {pathFile}, sheet {worksheet.Name}, cell {cell.Name}. Error : {e}");
                                }
                            }
                        }
                    }

                    EndLoop:
                    _logger.Info($"In sheet {worksheet.Name} continue next sheet in file path {pathFile}");
                }
            }

            pathFileRead = pathFile;
            _logger.Info($"End read file path {pathFile}");
        }

        return (pathFileRead, result);
    }

    static Employee GetEmployeeByName(string value, List<Employee> employees, string location)
    {
        var name = string.Empty;
        Employee employee = null;

        if (value.Contains(']'))
        {
            name = value.Split(']', StringSplitOptions.RemoveEmptyEntries)[0].Replace("[", string.Empty).Trim();
            employee = employees.FirstOrDefault(e =>
                e.ID.EqualsIgnoreCase(name));
        }
        else
        {
            name = value.Split(':')[0].Trim();
            employee = employees.FirstOrDefault(e =>
                e.Name.EqualsNameIgnoreCase(name) && e.Location.EqualsIgnoreCase(location));
        }

        return employee;
    }

    static DateTime GetTimeWork(string cellValue, DateTime timeWork, bool isBegin = true)
    {
        var timeSpan = GetTimeSpan(cellValue, isBegin);
        return new DateTime(timeWork.Year, timeWork.Month, timeWork.Day, timeSpan.Value.Hours, timeSpan.Value.Minutes,
            timeSpan.Value.Seconds);
    }

    static string GetTime(string input, bool isStart)
    {
        if (string.IsNullOrWhiteSpace(input))
            return null;

        int open = input.IndexOf('(');
        int close = input.IndexOf(')');

        if (open < 0 || close < 0 || close <= open)
            return null;

        string timePart = input.Substring(open + 1, close - open - 1);

        string[] parts = timePart.Split('-');
        if (parts.Length != 2)
            return null;

        return isStart ? parts[0] : parts[1];
    }

    static TimeSpan? GetTimeSpan(string input, bool isStart)
    {
        string t = GetTime(input, isStart);
        if (t == null) return null;

        t = t.Replace("h", ":");
        return TimeSpan.Parse(t);
    }

    static string GetMergedValue(Worksheet ws, Cell cell)
    {
        if (!cell.IsMerged)
            return cell.StringValue;

        int r = cell.Row;
        int c = cell.Column;

        foreach (CellArea area in ws.Cells.MergedCells)
        {
            if (r >= area.StartRow && r <= area.EndRow &&
                c >= area.StartColumn && c <= area.EndColumn)
            {
                return ws.Cells[area.StartRow, area.StartColumn].StringValue;
            }
        }

        return null;
    }

    private static DateTime? GetTimeInSheet(string sheetName)
    {
        return DateTime.TryParseExact(sheetName.Replace($"{NAMECALENDAR}-",
                string.Empty),
            "ddMMyyyy",
            CultureInfo.InvariantCulture, DateTimeStyles.None,
            out var time)
            ? time
            : DateTime.MinValue;
    }

    private static DateTime? GetTimeInTitle(this string title)
    {
        return DateTime.TryParseExact(title,
            "dd/MMM/yyyy",
            CultureInfo.InvariantCulture, DateTimeStyles.None,
            out var time)
            ? time
            : DateTime.MinValue;
    }

    private static bool IsCalendarNeedRead(Worksheet sheet, DateTime? startDate, DateTime? endDate)
    {
        var dateInCalendar = GetTimeInSheet(sheet.Name);
        if (dateInCalendar == DateTime.MinValue) return false;
        if (dateInCalendar > startDate && dateInCalendar < endDate || dateInCalendar.Value.AddDays(7) > startDate ||
            dateInCalendar.Value.AddDays(7) > endDate) return true;
        return false;
    }

    public static (string, List<Registration>) ReadFile(string path, List<Employee> employees, List<Location> locations,
        DateTime? date)
    {
        var result = new List<Registration>();
        var pathFileRead = "";
        foreach (var pathFile in Directory.GetFiles(path, "*.xls*", SearchOption.TopDirectoryOnly))
        {
            _logger.Info($"Begin read file path {pathFile}");
            var workbook = new Workbook(pathFile);
            foreach (var worksheet in workbook.Worksheets)
            {
                if (!worksheet.Name.Equals("Registration"))
                {
                    continue;
                }

                var position = new Dictionary<int, string>();
                foreach (Row row in worksheet.Cells.Rows)
                {
                    try
                    {
                        if (!position.Any())
                        {
                            foreach (Cell cell in row)
                            {
                                position.Add(cell.Column, cell.Value.ToString());
                            }
                        }
                        else
                        {
                            #region New logic

                            var instance =
                                CommonMethod.GetPropertyInstance(worksheet.Name, row, position) as Registration;
                            instance.Index = row.Index;
                            var employee = employees.FirstOrDefault(x => x.Name.EqualsIgnoreCase(instance.Name));
                            var name = string.Empty;
                            if (employee == null)
                            {
                                instance.Status = RegistrationStatus.ValidateFail;
                                instance.ErrorMessage = string.Format(ErrorMessage.NoFindEmployee, instance.Name);
                                continue;
                            }

                            name = employee.Name.GetLastName();

                            if (string.IsNullOrEmpty(instance.Location))
                            {
                                instance.Location = employee.Location;
                            }
                            else if (!instance.Location.EqualsIgnoreCase(employee.Location))
                            {
                                instance.Status = RegistrationStatus.ChangeLocation;
                                name = $"[{employee.ID}]{employee.Name.GetLastName()}";
                            }

                            instance.Name = name;
                            if (string.IsNullOrEmpty(instance.Shift))
                            {
                                var locationInner =
                                    locations.Where(x => x.LocationId.EqualsIgnoreCase(instance.Location));

                                foreach (var location in locationInner)
                                {
                                    var instanceClone = instance.Clone();
                                    instanceClone.Shift = location.Shift;
                                    if (instanceClone.EndTime == DateTime.MinValue &&
                                        instanceClone.StartTime == DateTime.MinValue)
                                    {
                                        if (location != null)
                                        {
                                            instanceClone.ID = employee.ID;
                                            instanceClone.DateWorked = date.GetTime(instanceClone.Weekday);
                                            instanceClone.EndTime = new DateTime(instanceClone.DateWorked.Year,
                                                instanceClone.DateWorked.Month,
                                                instanceClone.DateWorked.Day, location.EndTime.Hour, location.EndTime.Minute,
                                                location.EndTime.Second);
                                            instanceClone.StartTime = new DateTime(instanceClone.DateWorked.Year,
                                                instanceClone.DateWorked.Month,
                                                instanceClone.DateWorked.Day, location.StartTime.Hour,
                                                location.StartTime.Minute,
                                                location.StartTime.Second);
                                        }
                                    }
                                    else
                                    {
                                        instanceClone.ID = employee.ID;
                                        instanceClone.DateWorked = date.GetTime(instanceClone.Weekday);
                                        instanceClone.EndTime = new DateTime(instanceClone.DateWorked.Year,
                                            instanceClone.DateWorked.Month,
                                            instanceClone.DateWorked.Day, instanceClone.EndTime.Hour, instanceClone.EndTime.Minute,
                                            instanceClone.EndTime.Second);
                                        instanceClone.StartTime = new DateTime(instanceClone.DateWorked.Year,
                                            instanceClone.DateWorked.Month,
                                            instanceClone.DateWorked.Day, instanceClone.StartTime.Hour, instanceClone.StartTime.Minute,
                                            instanceClone.StartTime.Second);
                                        if (location != null &&
                                            (!location.StartTime.IsCompareTime(instanceClone.StartTime) ||
                                             !location.EndTime.IsCompareTime(instanceClone.EndTime)))
                                        {
                                            instanceClone.Status = RegistrationStatus.BreakShift;
                                        }
                                    }

                                    result.Add(instanceClone);
                                }
                            }
                            else
                            {
                                var location = locations.FirstOrDefault(x =>
                                    x.LocationId.EqualsIgnoreCase(instance.Location) && x.Shift.Equals(instance.Shift));
                                if (instance.EndTime == DateTime.MinValue && instance.StartTime == DateTime.MinValue)
                                {
                                    if (location != null)
                                    {
                                        instance.ID = employee.ID;
                                        instance.DateWorked = date.GetTime(instance.Weekday);
                                        instance.EndTime = new DateTime(instance.DateWorked.Year,
                                            instance.DateWorked.Month,
                                            instance.DateWorked.Day, location.EndTime.Hour, location.EndTime.Minute,
                                            location.EndTime.Second);
                                        instance.StartTime = new DateTime(instance.DateWorked.Year,
                                            instance.DateWorked.Month,
                                            instance.DateWorked.Day, location.StartTime.Hour, location.StartTime.Minute,
                                            location.StartTime.Second);
                                    }
                                }
                                else
                                {
                                    instance.ID = employee.ID;
                                    instance.DateWorked = date.GetTime(instance.Weekday);
                                    instance.EndTime = new DateTime(instance.DateWorked.Year, instance.DateWorked.Month,
                                        instance.DateWorked.Day, instance.EndTime.Hour, instance.EndTime.Minute,
                                        instance.EndTime.Second);
                                    instance.StartTime = new DateTime(instance.DateWorked.Year,
                                        instance.DateWorked.Month,
                                        instance.DateWorked.Day, instance.StartTime.Hour, instance.StartTime.Minute,
                                        instance.StartTime.Second);
                                    if (location != null && (!location.StartTime.IsCompareTime(instance.StartTime) ||
                                                             !location.EndTime.IsCompareTime(instance.EndTime)))
                                    {
                                        instance.Status = RegistrationStatus.BreakShift;
                                    }
                                }

                                result.Add(instance);
                            }

                            #endregion

                            #region old logic

                            // var instance = CommonMethod.GetPropertyInstance(worksheet.Name, row, position) as Registration;
                            // instance.Index = row.Index;
                            // var listEmployee = employees.Where(x => x.Name.EqualsNameIgnoreCase(instance.Name));
                            // Employee employee = null;
                            // var name = string.Empty;
                            // if (!listEmployee.Any())
                            // {
                            //     instance.Status = RegistrationStatus.ValidateFail;
                            //     instance.ErrorMessage = string.Format(ErrorMessage.NoFindEmployee, instance.Name);
                            //     continue;
                            // }
                            //
                            // if (listEmployee.Count() == 1)
                            // {
                            //     employee = listEmployee.FirstOrDefault();
                            //     name = employee.Name.GetLastName();
                            // }
                            // else
                            // {
                            //     employee = employees.FirstOrDefault(x => x.Name.EqualsIgnoreCase(instance.Name));
                            //     name = $"[{employee.ID}]{employee.Name.GetLastName()}";
                            // }
                            //
                            // var location = locations.FirstOrDefault(x =>
                            //     x.LocationId.EqualsIgnoreCase(employee?.Location) && x.Shift.Equals(instance.Shift));
                            // if (string.IsNullOrEmpty(instance.Location))
                            // {
                            //     if (location == null)
                            //     {
                            //         instance.Status = RegistrationStatus.ValidateFail;
                            //         instance.ErrorMessage = string.Format(ErrorMessage.NoGetSchedule, instance.Shift,
                            //             instance.Name, instance.Location);
                            //         continue;
                            //     }
                            //
                            //     instance.Location = location.LocationId;
                            // }
                            //
                            // if (!employee.Location.Equals(instance.Location))
                            // {
                            //     instance.Status = RegistrationStatus.ChangeLocation;
                            //     name = $"[{employee.ID}]{employee.Name.GetLastName()}";
                            //     location = locations.FirstOrDefault(x =>
                            //         x.LocationId.EqualsIgnoreCase(instance?.Location) &&
                            //         x.Shift.Equals(instance.Shift));
                            // }
                            //
                            //
                            // instance.Name = name;
                            // if (instance.EndTime == DateTime.MinValue && instance.StartTime == DateTime.MinValue)
                            // {
                            //     if (location != null)
                            //     {
                            //         instance.ID = employee.ID;
                            //         instance.DateWorked = date.GetTime(instance.Weekday);
                            //         instance.EndTime = new DateTime(instance.DateWorked.Year, instance.DateWorked.Month,
                            //             instance.DateWorked.Day, location.EndTime.Hour, location.EndTime.Minute,
                            //             location.EndTime.Second);
                            //         instance.StartTime = new DateTime(instance.DateWorked.Year,
                            //             instance.DateWorked.Month,
                            //             instance.DateWorked.Day, location.StartTime.Hour, location.StartTime.Minute,
                            //             location.StartTime.Second);
                            //     }
                            // }
                            // else
                            // {
                            //     instance.ID = employee.ID;
                            //     instance.DateWorked = date.GetTime(instance.Weekday);
                            //     instance.EndTime = new DateTime(instance.DateWorked.Year, instance.DateWorked.Month,
                            //         instance.DateWorked.Day, instance.EndTime.Hour, instance.EndTime.Minute,
                            //         instance.EndTime.Second);
                            //     instance.StartTime = new DateTime(instance.DateWorked.Year, instance.DateWorked.Month,
                            //         instance.DateWorked.Day, instance.StartTime.Hour, instance.StartTime.Minute,
                            //         instance.StartTime.Second);
                            //     if (location != null && (location.StartTime != instance.StartTime || location.EndTime != instance.EndTime))
                            //     {
                            //         instance.Status =  RegistrationStatus.BreakShift;
                            //     }
                            // }
                            //
                            // result.Add(instance);
                            //

                            #endregion
                        }
                    }
                    catch (Exception e)
                    {
                        _logger.Error(
                            $"Error when ReadFile, file path {pathFile}, sheet {worksheet.Name}, row {row.Index}. Error : {e}");
                    }
                }

                _logger.Info($"End read file path {pathFile}");
                pathFileRead = pathFile;
            }
        }

        var dic = result.GroupBy(i => i.Location).ToDictionary(i => i.Key, i => i.OrderBy(i => i.Order).ToList());
        return (pathFileRead, dic.Values.SelectMany(i => i).ToList());
    }

    public static (List<Employee>, List<Location>, List<Holiday>) ReadFileInternal()
    {
        var listEmployee = new List<Employee>();
        var listLocation = new List<Location>();
        var holidays = new List<Holiday>();
        foreach (var pathFile in Directory.GetFiles(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Excel"),
                     "*.xlsx"))
        {
            var workbook = new Workbook(pathFile);

            foreach (var worksheet in workbook.Worksheets)
            {
                var position = new Dictionary<int, string>();
                foreach (Row row in worksheet.Cells.Rows)
                {
                    try
                    {
                        if (!position.Any())
                        {
                            foreach (Cell cell in row)
                            {
                                position.Add(cell.Column, cell.Value.ToString());
                            }
                        }
                        else
                        {
                            var instance = CommonMethod.GetPropertyInstance(worksheet.Name, row, position);
                            if (worksheet.Name.EqualsIgnoreCase("Employee"))
                            {
                                listEmployee.Add(instance as Employee);
                            }
                            else if (worksheet.Name.EqualsIgnoreCase("Holiday"))
                            {
                                holidays.Add(instance as Holiday);
                            }
                            else
                            {
                                listLocation.Add(instance as Location);
                            }
                        }
                    }
                    catch (Exception e)
                    {
                        _logger.Error(
                            $"Error when read Read File Internal, sheet {worksheet.Name}, row {row.Index}. Error {e}");
                    }
                }
            }
        }

        return (listEmployee, listLocation, holidays);
    }

    private static Worksheet CheckWorkSheet(Workbook workbook, string? sheetName)
    {
        if (workbook.Worksheets["Evaluation Warning"] != null) workbook.Worksheets.RemoveAt($"Evaluation Warning");
        if (workbook.Worksheets[sheetName] != null) workbook.Worksheets.RemoveAt(sheetName);
        return workbook.Worksheets.Add(sheetName);
    }

    public static void WriteCalendar(string path, List<Employee> employees, DateTime? time, List<string> weekDate,
        List<WorkCalendar> listCalendar, Dictionary<string, Dictionary<string, Location>> locationDic,
        List<Registration> listNoRegistration)
    {
        var locationCalendar = listCalendar.GroupBy(i => i.Location)
            .ToDictionary(i => i.Key, i => i.GroupBy(i => i.WeekDay)
                .ToDictionary(i => i.Key, i => i.GroupBy(i => i.Shift)
                    .ToDictionary(i => i.Key, i => i.ToList())));
        var workbook = new Workbook(path);
        var worksheet = CheckWorkSheet(workbook, $"{NAMECALENDAR}-{time:ddMMyyyy}");
        var indexColumn = 1;
        var indexRow = 2;

        #region Lịch sử dụng đã sắp xếp

        worksheet.Cells[0, 0].PutValue("Lịch đăng kí chính thức");
        worksheet.Cells[0, 0].SetStyle(GetStyle(worksheet.Cells[0, 0]));
        worksheet.Cells.Merge(0, 0, 1, weekDate.Count + 2);
        foreach (var (location, shift) in locationDic)
        {
            var position = WriteTitle(worksheet, weekDate, shift, location, time, indexColumn, ref indexRow);
            foreach (var dayInWeek in weekDate)
            {
                foreach (var item in shift)
                {
                    var row = position.locationShift[location][item.Key];
                    if (locationCalendar.TryGetValue(location, out var dayLocation) &&
                        dayLocation.TryGetValue(dayInWeek, out var shiftLocation) &&
                        shiftLocation.TryGetValue(item.Key, out var shiftWeek))
                    {
                        foreach (var work in shiftWeek)
                        {
                            foreach (var registration in
                                     work.Registrations.Where(i => i.Status == RegistrationStatus.Ok))
                            {
                                Cell cell = worksheet.Cells[row++, position.weekPosion[work.WeekDay]];
                                cell.PutValue(registration.ConvertDataToDisplay());
                                var employee = employees.FirstOrDefault(e => e.ID == registration.ID);
                                if (!registration.Location.EqualsIgnoreCase(employee.Location))
                                    cell.SetStyle(GetStyle(cell, isCenter: false, CHANGELOCATION));
                                if (!registration.StartTime.IsCompareTime(item.Value.StartTime) ||
                                    !registration.EndTime.IsCompareTime(item.Value.EndTime))
                                {
                                    cell.SetStyle(GetStyle(cell, isCenter: false, BREAKSHIFT));
                                }
                            }
                        }
                    }
                }
            }

            worksheet.AutoFitColumns();
            worksheet.AutoFitRows();
        }

        BorderRange(workbook,
            $"{CellsHelper.ColumnIndexToName(0)}{1}:{CellsHelper.ColumnIndexToName(weekDate.Count + 1)}{indexRow}",
            worksheet.Index);

        #endregion

        #region Lịch đăng kí làm việc kể cả không được sử dụng

        worksheet.Cells[indexRow + 2, 0].PutValue("Lịch đăng kí toàn bộ nhân viên");
        worksheet.Cells[indexRow + 2, 0].SetStyle(GetStyle(worksheet.Cells[indexRow + 2, 0]));
        worksheet.Cells.Merge(indexRow + 2, 0, 1, weekDate.Count + 2);
        BorderRange(workbook,
            $"{CellsHelper.ColumnIndexToName(0)}{1}:{CellsHelper.ColumnIndexToName(weekDate.Count + 1)}{indexRow}",
            worksheet.Index);
        indexRow += 3;
        var title = indexRow;
        foreach (var (location, shift) in locationDic)
        {
            var position = WriteTitleAll(workbook, worksheet.Index, weekDate, shift, location, time, indexColumn,
                locationCalendar, title, ref indexRow);
            foreach (var dayInWeek in weekDate)
            {
                foreach (var item in shift)
                {
                    var row = position.locationShift[location][item.Key];
                    if (locationCalendar.TryGetValue(location, out var dayLocation) &&
                        dayLocation.TryGetValue(dayInWeek, out var shiftLocation) &&
                        shiftLocation.TryGetValue(item.Key, out var shiftWeek))
                    {
                        foreach (var work in shiftWeek)
                        {
                            foreach (var registration in work.Registrations)
                            {
                                var cell = worksheet.Cells[row++, position.weekPosion[work.WeekDay]];
                                cell.PutValue(registration.ConvertDataToDisplay());
                                var employee = employees.FirstOrDefault(e => e.ID == registration.ID);
                                if (!registration.Location.EqualsIgnoreCase(employee.Location))
                                    cell.SetStyle(GetStyle(cell, isCenter: false, CHANGELOCATION));
                                if (registration.Status == RegistrationStatus.NotUse)
                                    cell.SetStyle(GetStyle(cell, isCenter: false, NOTUSE));
                                if (!registration.StartTime.IsCompareTime(item.Value.StartTime) ||
                                    !registration.EndTime.IsCompareTime(item.Value.EndTime))
                                {
                                    cell.SetStyle(GetStyle(cell, isCenter: false, BREAKSHIFT));
                                }
                            }
                        }
                    }
                }
            }
        }

        #endregion

        #region In toàn bộ lịch đa đăng kí

        var rowRegistrationNoUse = indexRow + 2;
        var array = new ArrayList
        {
            "Name",
            "Weekday",
            "Shift",
            "StartTime",
            "EndTime",
            "Location",
            "Status"
        };

        worksheet.Cells[rowRegistrationNoUse, 0].PutValue("Trạng thái đăng kí sử dụng");
        worksheet.Cells[rowRegistrationNoUse, 0].SetStyle(GetStyle(worksheet.Cells[0, 0]));
        worksheet.Cells.Merge(rowRegistrationNoUse++, 0, 1, array.Count);
        var beginSchedule = rowRegistrationNoUse;
        worksheet.Cells.ImportArrayList(array, rowRegistrationNoUse++, 0, false);
        foreach (var registration in listNoRegistration.OrderBy(i => i.Weekday).ThenBy(i => i.Shift)
                     .ThenBy(i => i.Location).ToList())
        {
            try
            {
                var employee = GetEmployeeByName(registration.Name, employees, registration.Location);
                var location = locationDic[registration.Location][registration.Shift];
                var innerArray = new ArrayList
                {
                    employee.Name,
                    registration.Weekday,
                    registration.Shift,
                    !registration.StartTime.IsCompareTime(location.StartTime) ||
                    !registration.EndTime.IsCompareTime(location.EndTime)
                        ? $"{registration.StartTime.Hour:00}:{registration.StartTime.Minute:00}"
                        : string.Empty,
                    !registration.StartTime.IsCompareTime(location.StartTime) ||
                    !registration.EndTime.IsCompareTime(location.EndTime)
                        ? $"{registration.EndTime.Hour:00}:{registration.EndTime.Minute:00}"
                        : string.Empty,
                    employee.Location.EqualsIgnoreCase(registration.Location) ? string.Empty : registration.Location,
                    registration.Status.ToString()
                };
                worksheet.Cells.ImportArrayList(innerArray, rowRegistrationNoUse++, 0, false);
            }
            catch (Exception e)
            {
                _logger.Error(
                    $"Error while import Trạng thái đăng kí sử dụng, registration {registration.ID}, location {registration.Location}, shift {registration.Shift}, Error {e} ");
            }
        }

        #endregion

        BorderRange(workbook,
            $"{CellsHelper.ColumnIndexToName(0)}{beginSchedule}:{CellsHelper.ColumnIndexToName(array.Count - 1)}{rowRegistrationNoUse}",
            worksheet.Index);

        worksheet.AutoFitRows();
        worksheet.AutoFitColumns();
        workbook.Save(path);
    }

    private static (Dictionary<string, int> weekPosion, Dictionary<string, Dictionary<string, int>> locationShift)
        WriteTitleAll(Workbook workbook, int indexSheet, List<string> weekDate,
            Dictionary<string, Location> shift, string location, DateTime? time, int columnBegin,
            Dictionary<string, Dictionary<string, Dictionary<string, List<WorkCalendar>>>> locationCalendar,
            int rowTitle,
            ref int rowBegin)
    {
        var worksheet = workbook.Worksheets[indexSheet];
        var startColumn = 2;
        var weekPosition = new Dictionary<string, int>();
        var locationShift = new Dictionary<string, Dictionary<string, int>>();
        for (int i = 0; i < weekDate.Count; i++)
        {
            Cell cell = worksheet.Cells[rowTitle, startColumn + i];
            cell.PutValue($"{weekDate[i]} ({time.Value.AddDays(i):dd/MM})");
            weekPosition.TryAdd(weekDate[i], startColumn + i);
            cell.SetStyle(GetStyle(cell));
        }

        rowBegin++;
        var startRow = rowBegin;
        List<WorkCalendar> calendars = locationCalendar
            .SelectMany(loc => loc.Value.Values) // weekday
            .SelectMany(week => week.Values) // shift
            .SelectMany(list => list) // calendars
            .ToList();
        foreach (var item in shift)
        {
            worksheet.Cells[rowBegin, 0].PutValue(location);
            if (locationShift.TryGetValue(location, out var shiftPosition))
            {
                if (!shiftPosition.ContainsKey(item.Key))
                {
                    shiftPosition.TryAdd(item.Key, rowBegin);
                }
            }
            else
            {
                locationShift.Add(location, new Dictionary<string, int>
                {
                    { item.Key, rowBegin }
                });
            }

            var list = calendars.Where(i => item.Key.EqualsIgnoreCase(i.Shift) && location.EqualsIgnoreCase(i.Location))
                .ToList();
            int maxRegistrations = list
                .Select(c => c.Registrations.Count)
                .DefaultIfEmpty(3)
                .Max();
            worksheet.Cells[rowBegin, columnBegin].PutValue(item.Key);
            worksheet.Cells.Merge(rowBegin, 1, maxRegistrations, 1);
            worksheet.Cells[rowBegin, columnBegin].SetStyle(GetStyle(worksheet.Cells[rowBegin, columnBegin]));
            rowBegin += maxRegistrations;
        }

        worksheet.Cells[startRow, 0].PutValue(location);
        worksheet.Cells.Merge(startRow, 0, rowBegin - startRow, 1);
        worksheet.Cells[startRow, 0].SetStyle(GetStyle(worksheet.Cells[startRow, 0]));
        BorderRange(workbook,
            $"{CellsHelper.ColumnIndexToName(0)}{rowTitle}:{CellsHelper.ColumnIndexToName(weekDate.Count + 1)}{rowBegin}",
            indexSheet);
        return (weekPosition, locationShift);
    }

    private static void BorderRange(Workbook workbook, string address, int indexSheet)
    {
        Range range = workbook.Worksheets.CreateRange(address, indexSheet);
        Style style = workbook.CreateStyle();
        style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
        style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
        style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
        style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
        StyleFlag flag = new StyleFlag { Borders = true };
        range.ApplyStyle(style, flag);
    }

    private static Style GetStyle(Cell cell, bool isCenter = true, Color? colour = null)
    {
        Style style = cell.GetStyle();
        if (isCenter)
        {
            style.HorizontalAlignment = TextAlignmentType.Center;
            style.VerticalAlignment = TextAlignmentType.Center;
        }

        style.Pattern = BackgroundType.Solid;
        style.ForegroundColor = colour ?? Color.White;
        style.Font.Color = Color.Black;
        return style;
    }

    private static (Dictionary<string, int> weekPosion, Dictionary<string, Dictionary<string, int>> locationShift)
        WriteTitle(Worksheet worksheet, List<string> weekDate,
            Dictionary<string, Location> shift, string location, DateTime? time, int columnBegin, ref int rowBegin)
    {
        var rowIndex = 1;
        var startColumn = 2;
        var weekPosition = new Dictionary<string, int>();
        var locationShift = new Dictionary<string, Dictionary<string, int>>();
        for (int i = 0; i < weekDate.Count; i++)
        {
            Cell cell = worksheet.Cells[rowIndex, startColumn + i];
            cell.PutValue($"{weekDate[i]} ({time.Value.AddDays(i):dd/MM})");
            weekPosition.TryAdd(weekDate[i], startColumn + i);
            cell.SetStyle(GetStyle(cell));
        }

        int startRow = rowBegin;

        foreach (var item in shift)
        {
            worksheet.Cells[rowBegin, 0].PutValue(location);
            if (locationShift.TryGetValue(location, out var shiftPosition))
            {
                if (!shiftPosition.ContainsKey(item.Key))
                {
                    shiftPosition.TryAdd(item.Key, rowBegin);
                }
            }
            else
            {
                locationShift.Add(location, new Dictionary<string, int>
                {
                    { item.Key, rowBegin }
                });
            }

            worksheet.Cells[rowBegin, columnBegin].PutValue(item.Key);
            worksheet.Cells.Merge(rowBegin, 1, 3, 1);
            worksheet.Cells[rowBegin, columnBegin].SetStyle(GetStyle(worksheet.Cells[rowBegin, columnBegin]));
            rowBegin += 3;
        }

        worksheet.Cells[startRow, 0].PutValue(location);
        worksheet.Cells.Merge(startRow, 0, rowBegin - startRow, 1);
        worksheet.Cells[startRow, 0].SetStyle(GetStyle(worksheet.Cells[startRow, 0]));
        return (weekPosition, locationShift);
    }

    public static void WriteSalary(string filePath, List<Registration> registrations, List<string> titleSalary, List<Location> locations,
        List<Employee> employees, DateTime? startTime, DateTime? endTime, List<Holiday> holidays)
    {
        var registrationDic = registrations.GroupBy(x => x.ID)
            .ToDictionary(x => x.Key, x => x.GroupBy(i => i.DateWorked.ToString("dd/MMM/yyyy"))
                .ToDictionary(i => i.Key, i => i.OrderBy(i => i.StartTime).ToList()));
        var workBook = new Workbook(filePath);
        var worksheet = CheckWorkSheet(workBook, $"{startTime:ddMMyyyy}-{endTime:ddMMyyyy}");
        var salaryTitleAndPosition = GetTitleSalary(titleSalary, startTime, endTime);
        worksheet.Cells.ImportArrayList(salaryTitleAndPosition.title, 0, 0, false);
        var rowIndex = 1;
        foreach (var employee in employees)
        {
            double totalHours = 0D;
            double bonus = 0D;
            var allowInMonth = 0D;
            worksheet.Cells[rowIndex, 0].PutValue(employee.ID);
            worksheet.Cells[rowIndex, 1].PutValue(employee.Name);
            if (registrationDic.TryGetValue(employee.ID, out var registration))
            {
                foreach (var (time, index) in salaryTitleAndPosition.position)
                {
                    try
                    {
                        if (registration.TryGetValue(time, out var registrationInTime))
                        {
                            var byLocation = registrationInTime.GroupBy(i => i.Location).ToDictionary(i => i.Key, i => i.ToList());
                            var hourInTimeWork = 0D;
                            foreach (var (location , list) in byLocation)
                            {
                                var listAfterCheckTime = ConvertListRegistration(list);
                                 hourInTimeWork += listAfterCheckTime.Sum(i => i.GetTimeDifference());
                                var locationWork = locations.FirstOrDefault(l => l.LocationId.EqualsIgnoreCase(location));
                                // số giờ làm phải đạt mốc mới đươc só tiền tương ứng. nếu được 40k thì +2 trong tháng
                                var numberAllow = locationWork.GetAllowance(listAfterCheckTime.Sum(i => i.GetTimeDifference()));
                                allowInMonth += numberAllow / ALLOWANCE;
                                totalHours += listAfterCheckTime.Sum(i => i.GetTimeDifference());
                                worksheet.Cells[rowIndex, index].PutValue(hourInTimeWork);
                                var holiday = holidays.FirstOrDefault(i => time.GetTimeInTitle().GetHoliday(i.Day));
                                if (holiday != null)
                                {
                                    bonus += (holiday.Bonus - 1) * hourInTimeWork;
                                }
                            }
                           
                        }
                        else
                        {
                            worksheet.Cells[rowIndex, index].PutValue(string.Empty);
                        }
                    }
                    catch (Exception e)
                    {
                        _logger.Error(
                            $"Error when execute WriteSalary, file path {filePath}, sheet {worksheet.Name}, time {time}, employee {employee.Name}. Error : {e}");
                    }
                }
            }

            foreach (var item in titleSalary)
            {
                worksheet.Cells[rowIndex, salaryTitleAndPosition.position[item]]
                    .PutValue(CalculateValue(item, totalHours, bonus, employee.Salary, startTime, allowInMonth));
            }

            rowIndex++;
        }

        BorderRange(workBook,
            $"{CellsHelper.ColumnIndexToName(0)}{1}:{CellsHelper.ColumnIndexToName(salaryTitleAndPosition.title.Count - 1)}{rowIndex}",
            worksheet.Index);
        worksheet.AutoFitRows();
        worksheet.AutoFitColumns();
        workBook.Save(filePath);
    }

    private static List<Registration> ConvertListRegistration(List<Registration> value)
    {
        var list = new List<Registration>();
        foreach (var item in value.OrderByDescending(i => i.Shift))
        {
            if (item.Location.EqualsIgnoreCase(CommonMethod.PBC))
            {
                list.Add(item);
            }
            else if (item.Location.EqualsIgnoreCase(CommonMethod.HV))
            {
                if (item.Shift.EqualsIgnoreCase(CommonMethod.SpecialShiftAfternoon))
                {
                    if (value.Any(i =>
                            i.Shift.EqualsIgnoreCase(CommonMethod.SpecialShiftNight) &&
                            i.Location.EqualsIgnoreCase(item.Location)))
                    {
                        item.EndTime = item.EndTime.AddMinutes(-30);
                        list.Add(item);
                    }
                    else
                    {
                        list.Add(item);
                    }
                }
                else
                {
                    list.Add(item);
                }
            }
        }

        return list;
    }

    private static string CalculateValue(string value, double totalHours, double bonus, int salary, DateTime? time,
        double allowInMonth)
    {
        switch (value)
        {
            case "Tổng số giờ trong tháng": return totalHours.ToString();
            case "Số ca phụ cấp (20k/ca)": return allowInMonth.ToString();
            case "Thưởng": return (bonus * salary).ToString("#,##0");
            case "Tổng tiền lương trong tháng": return (totalHours * salary).ToString("#,##0");
            case "Tổng tiền phụ cấp trong tháng": return (allowInMonth * ALLOWANCE).ToString("#,##0");
            case "Tổng tiền thực nhận":
                return ((allowInMonth * ALLOWANCE) + (totalHours * salary + bonus * salary)).ToString("#,##0");
            case "Tháng": return time.Value.ToString("MMM/yy");
            default: return string.Empty;
        }
    }

    private static (ArrayList title, Dictionary<string, int> position) GetTitleSalary(List<string> titleSalary,
        DateTime? startTime, DateTime? endTime)
    {
        var array = new ArrayList();
        var position = new Dictionary<string, int>();
        array.Add("STT.");
        array.Add("Họ Và Tên");
        var index = 2;
        for (var i = 0; i <= (endTime.Value - startTime.Value).Days; i++)
        {
            var date = startTime.Value.AddDays(i).ToString("dd/MMM/yyyy");
            array.Add(date);
            position.TryAdd(date, index++);
        }

        foreach (var title in titleSalary)
        {
            array.Add(title);
            position.TryAdd(title, index++);
        }

        return (array, position);
    }
}