using System.Text.Json;
using Aspose.Cells;

namespace Calendar;

public static class CommonMethod
{
    public static MLogger _logger = MLogger.GetInstance();
    public static string HV = "HV";
    public static string PBC = "PBC";
    public static int ShiftInPBC = 2;
    public static int ShiftInHV = 2;
    public static string SpecialShiftAfternoon = "Chiều";
    public static string SpecialShiftNight = "Tối";

    public static object GetPropertyInstance(string nameObject, Row row, Dictionary<int, string> position)
    {
        Type type = Type.GetType($"Calendar.{nameObject}");
        var instance = Activator.CreateInstance(type);
        foreach (Cell cell in row)
        {
            try
            {
                if (cell.Value != null && !string.IsNullOrEmpty(cell.Value.ToString().Trim()))
                    instance.GetType().GetProperty(position[cell.Column]).SetValue(instance, cell.Value);
            }
            catch (Exception e)
            {
                _logger.Error($"Error while GetPropertyInstance {nameObject} in cell {cell.Name} have error {e}");
            }
        }

        return instance;
    }

    public static bool EqualsIgnoreCase(this string nameObject, string value)
    {
        if(nameObject is null || value is null) return false;
        return nameObject.Trim().Equals(value.Trim(), StringComparison.OrdinalIgnoreCase);
    }

    public static bool EqualsNameIgnoreCase(this string nameObject, string value)
    {
        return GetLastName(nameObject).Equals(GetLastName(value), StringComparison.OrdinalIgnoreCase);
    }
 
    public static string GetLastName(this string name)
    {
        if (string.IsNullOrEmpty(name)) return string.Empty;
        return name.Split(' ', StringSplitOptions.RemoveEmptyEntries).Last();
    }

    public static string ConvertDataToDisplay(this Registration registration)
    {
        var name = registration.Name;
        var time =
            $"{registration.StartTime.Hour:00}h{registration.StartTime.Minute:00}-{registration.EndTime.Hour:00}h{registration.EndTime.Minute:00}";
        return $"{name}:({time})";
    }

    public static bool GetHoliday(this DateTime? sourceDate, DateTime? targetDate)
    {
        if (sourceDate.HasValue && targetDate.HasValue)
        {
            if (sourceDate.Value.Day == targetDate.Value.Day &&
                sourceDate.Value.Month == targetDate.Value.Month) return true;
        }

        return false;
    }
    public static T Clone<T>(this T source)
    {
        var json = JsonSerializer.Serialize(source);
        return JsonSerializer.Deserialize<T>(json);
    }
    public static bool IsCompareTime(this DateTime sourceDate, DateTime targetDate)
    {
      return sourceDate.Hour == targetDate.Hour && sourceDate.Minute == targetDate.Minute;
    }
    public static List<WorkCalendar> GetRegistrationInWeekDayAndShift(this List<Registration> registrations,
        string weekday, Dictionary<string, Location> locations, DateTime? date, string location,
        List<Employee> employees)
    {
        var registrationByShift = registrations.Where(i => i.Status == RegistrationStatus.CancelSchedule ||  i.Status == RegistrationStatus.BreakShift)
            .GroupBy(item => item.Shift, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(
                item => item.Key,
                item => item.DistinctBy(i => i.ID).ToList()
            )
            .OrderBy(x => x.Value.Count)
            .ToDictionary(x => x.Key, i => i.Value);
        var calendarInLocation = GetCalendarDefault(weekday, locations, date);
        var supportDifferenceLocation = registrations.Where(i => i.Status == RegistrationStatus.ChangeLocation)
            .GroupBy(i => i.Shift)
            .ToDictionary(i => i.Key, i => i.OrderBy(i => i.Order).ToList());
        var supportBreakShift = registrations.Where(i => i.Status == RegistrationStatus.BreakShift)
            .GroupBy(i => i.Shift)
            .ToDictionary(i => i.Key, i => i.OrderBy(i => i.Order).ToList());
        // ưu tiên người đăng kí chỉ có 1 ca trong ngày
        var onlyOneShift = registrations.Where(i => i.Status == RegistrationStatus.CancelSchedule)
            .GroupBy(i => i.ID, StringComparer.OrdinalIgnoreCase)
            .OrderBy(g => g.Count()).Where(g => g.Count() == 1).ToDictionary(i => i.Key, i => i.First());

        foreach (var (_, registrationOnlyOneShift) in onlyOneShift)
        {
            var item = calendarInLocation.FirstOrDefault(i =>
                i.WeekDay.EqualsIgnoreCase(registrationOnlyOneShift.Weekday) &&
                i.Shift.EqualsIgnoreCase(registrationOnlyOneShift.Shift) &&
                i.WorkDate == registrationOnlyOneShift.DateWorked);
            if (item != null)
            {
                if (item.Registrations.Count(i => i.Status == RegistrationStatus.Ok) < ShiftInHV)
                {
                    item.Registrations.Add(registrationOnlyOneShift);
                    registrationOnlyOneShift.Status = RegistrationStatus.Ok;
                }
            }
        }

        // ưu tiên xếp các bạn đúng địa điểm trước
        foreach (var (shift, groupByShift) in registrationByShift)
        {
            var calendar = calendarInLocation.FirstOrDefault(i => i.Shift == shift);
            var count = location.EqualsIgnoreCase(HV)
                ? ShiftInHV - calendar.Registrations.Count
                : ShiftInPBC - calendar.Registrations.Count;
            foreach (var item in groupByShift)
            {
                if (!IsExistsInDay(calendarInLocation, item.ID))
                {
                    calendar.Registrations.Add(item);
                    if (count-- > 0) item.Status = RegistrationStatus.Ok;
                }
            }
        }

        // kiểm tra lại nếu chưa đủ người thì chấp nhận add thêm người đã đăng kí trong ngày
        foreach (var calendar in calendarInLocation.OrderBy(i => i.Registrations.Count))
        {
         
            if (calendar.Registrations.Count(i => i.Status == RegistrationStatus.Ok) !=
                (location.EqualsIgnoreCase(HV) ? ShiftInHV : ShiftInPBC))
            {
                if (registrationByShift.TryGetValue(calendar.Shift, out var registrationList))
                {
                    foreach (var registration in registrationList)
                    {
                        try
                        {
                            if (calendar.Registrations.Count(i => i.Status == RegistrationStatus.Ok) ==
                                (location.EqualsIgnoreCase(HV) ? ShiftInHV : ShiftInPBC))
                            {
                                if (!IsExistsInCalendar(calendar, registration.ID))
                                {
                                    calendar.Registrations.Add(registration);
                                    registration.Status = RegistrationStatus.NotUse;
                                }
                            }
                            else
                            {
                                if (!IsExistsInCalendar(calendar, registration.ID))
                                {
                                    var isExists = calendar.Registrations.FirstOrDefault();
                                    var employee = employees.FirstOrDefault(e => e.ID.EqualsIgnoreCase(isExists?.ID));
                                    var add = registrationList
                                        .Where(i => !(employee?.BanList.Contains(i.ID) ?? false))
                                        .FirstOrDefault(i => i.Status != RegistrationStatus.Ok);
                                    if (add != null)
                                    {
                                        if (!IsExistsMaxInDay(calendarInLocation, add.ID,
                                                location.EqualsIgnoreCase(HV) ? ShiftInHV : ShiftInPBC - 1))
                                        {
                                            calendar.Registrations.Add(add);
                                            add.Status = RegistrationStatus.Ok;
                                        }
                                        else
                                        {
                                            if (!IsExistsMaxInDay(calendarInLocation, registration.ID,
                                                    location.EqualsIgnoreCase(HV) ? ShiftInHV : ShiftInPBC - 1))
                                            {
                                                calendar.Registrations.Add(registration);
                                                registration.Status = RegistrationStatus.Ok;
                                            }
                                        }
                                    }
                                    else
                                    {
                                        if (!IsExistsMaxInDay(calendarInLocation, registration.ID,
                                                location.EqualsIgnoreCase(HV) ? ShiftInHV : ShiftInPBC - 1))
                                        {
                                            calendar.Registrations.Add(registration);
                                            registration.Status = RegistrationStatus.Ok;
                                        }
                                        else
                                        {
                                            calendar.Registrations.Add(registration);
                                            registration.Status = RegistrationStatus.NotUse;
                                        }
                                    }
                                }
                            }
                        }
                        catch (Exception e)
                        {
                            _logger.Error($"Error when Add Registration {registration.ID} . Error : {e}");
                        }
                    }
                }
            }
        }

        // kiểm tra lại nếu chưa đủ người thì chấp nhận add thêm người đã đăng kí trái location
        foreach (var calendar in calendarInLocation)
        {
            if (calendar.Registrations.Count(i =>
                    i.Status == RegistrationStatus.Ok || i.Status == RegistrationStatus.ChangeLocation) !=
                (location.EqualsIgnoreCase(HV) ? ShiftInHV : ShiftInPBC))
            {
                if (supportDifferenceLocation.TryGetValue(calendar.Shift, out var registrationList))
                {
                    foreach (var registration in registrationList)
                    {
                        if (calendar.Registrations.Count(i =>
                                i.Status == RegistrationStatus.Ok || i.Status == RegistrationStatus.ChangeLocation) ==
                            (location.EqualsIgnoreCase(HV) ? ShiftInHV : ShiftInPBC))
                        {
                            calendar.Registrations.Add(registration);
                            // registration.Status = RegistrationStatus.NotUse;
                        }
                        else
                        {
                            if (!IsExistsInCalendar(calendar, registration.ID))
                            {
                                calendar.Registrations.Add(registration);
                                registration.Status = RegistrationStatus.Ok;
                            }
                        }
                    }
                }
            }
            else
            {
                if (supportDifferenceLocation.TryGetValue(calendar.Shift, out var registrationList))
                {
                    foreach (var registration in registrationList)
                    {
                        if (!IsExistsInCalendar(calendar, registration.ID))
                        {
                            calendar.Registrations.Add(registration);
                            // registration.Status = RegistrationStatus.NotUse;
                        }
                    }
                }
            }
        }
        // kiểm tra lại nếu chưa đủ người thì chấp nhận add thêm người đăng kí ca gãy

        foreach (var calendar in calendarInLocation)
        {
            if (supportBreakShift.TryGetValue(calendar.Shift, out var registrationList))
            {
                foreach (var registration in registrationList)
                {
                    if (calendar.Registrations.Count(i => i.Status == RegistrationStatus.Ok) < ShiftInHV)
                    {
                        if (!IsExistsInCalendar(calendar, registration.ID))
                        {
                            if (!IsExistsMaxInDay(calendarInLocation,  registration.ID, location.EqualsIgnoreCase(HV) ? ShiftInHV : ShiftInPBC - 1))
                            {
                                registration.Status = RegistrationStatus.Ok;
                                calendar.Registrations.Add(registration);
                            }
                            else
                            {
                                calendar.Registrations.Add(registration);
                            }
                           
                        }
                   
                    } else 
                    {
                        if (!IsExistsInCalendar(calendar, registration.ID))
                        {
                            calendar.Registrations.Add(registration);
                        }
                    }
                }
            }
        }
        // kiểm tra có thiếu sót không
        var NotUsed = registrations.Where(i => i.Status == RegistrationStatus.CancelSchedule)
            .GroupBy(i => i.Shift)
            .ToDictionary(i => i.Key, i => i.OrderBy(i => i.Order).ToList());
        foreach (var calendar in calendarInLocation)
        {
            if (NotUsed.TryGetValue(calendar.Shift, out var registrationList))
            {
                foreach (var registration in registrationList)
                {
                    if (!IsExistsInCalendar(calendar, registration.ID))
                    {
                        calendar.Registrations.Add(registration);
                        registration.Status = RegistrationStatus.NotUse;
                    }
                    else
                    {
                        registration.Status = RegistrationStatus.NotUse;
                    }
                }
            }
        }

        return calendarInLocation;
    }

    private static bool IsExistsInDay(List<WorkCalendar> calendarInLocation, string ID) =>
        calendarInLocation.Any(i => IsExistsInCalendar(i, ID));

    private static bool IsExistsMaxInDay(List<WorkCalendar> calendarInLocation, string ID, int max) =>
        calendarInLocation.SelectMany(i => i.Registrations)
            .Count(reg => reg.ID.EqualsIgnoreCase(ID) && reg.Status == RegistrationStatus.Ok) == max;

    private static bool IsExistsInCalendar(WorkCalendar calendarInLocation, string ID) =>
        calendarInLocation.Registrations.Any(i => i.ID.EqualsIgnoreCase(ID));

    private static List<WorkCalendar> GetCalendarDefault(string weekday, Dictionary<string, Location> locations,
        DateTime? date)
    {
        var result = new List<WorkCalendar>();
        foreach (var location in locations)
        {
            result.Add(new WorkCalendar
            {
                Location = location.Value.LocationId,
                WeekDay = weekday,
                Shift = location.Key,
                WorkDate = date.GetTime(weekday)
            });
        }

        return result;
    }

    public static DayOfWeek GetDateOfWeek(this string timeZone)
    {
        return timeZone switch
        {
            "Thứ 2" => DayOfWeek.Monday,
            "Thứ 3" => DayOfWeek.Tuesday,
            "Thứ 4" => DayOfWeek.Wednesday,
            "Thứ 5" => DayOfWeek.Thursday,
            "Thứ 6" => DayOfWeek.Friday,
            "Thứ 7" => DayOfWeek.Saturday,
            "Chủ Nhật" => DayOfWeek.Sunday,
        };
    }

    public static DateTime GetTime(this DateTime? time, string timeZone)
    {
        var dayOfWeek = GetDateOfWeek(timeZone);
        while (time.Value.DayOfWeek != dayOfWeek)
        {
            time = time.Value.AddDays(1);
        }

        return time.Value;
    }
}