using System.Globalization;
using System.Text.Json;

namespace Calendar;

public static class ConvertMethod
{
    public static T Clone<T>(this T source)
    {
        var json = JsonSerializer.Serialize(source);
        return JsonSerializer.Deserialize<T>(json);
    }

    public static bool IsCompareTime(this DateTime sourceDate, DateTime targetDate)
    {
        return sourceDate.Hour == targetDate.Hour && sourceDate.Minute == targetDate.Minute;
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

    public static void ConvertTime(this Registration? registration, Location? location, DateTime? date,
        Employee? employee)
    {
        if (registration.EndTime == DateTime.MinValue &&
            registration.StartTime == DateTime.MinValue)
        {
            if (location != null)
            {
                registration.ID = employee.ID;
                registration.DateWorked = date.GetTime(registration.Weekday);
                registration.EndTime = new DateTime(registration.DateWorked.Year,
                    registration.DateWorked.Month,
                    registration.DateWorked.Day, location.EndTime.Hour, location.EndTime.Minute,
                    location.EndTime.Second);
                registration.StartTime = new DateTime(registration.DateWorked.Year,
                    registration.DateWorked.Month,
                    registration.DateWorked.Day, location.StartTime.Hour,
                    location.StartTime.Minute,
                    location.StartTime.Second);
            }
        }
        else
        {
            registration.ID = employee.ID;
            registration.DateWorked = date.GetTime(registration.Weekday);
            registration.EndTime = new DateTime(registration.DateWorked.Year,
                registration.DateWorked.Month,
                registration.DateWorked.Day, registration.EndTime.Hour, registration.EndTime.Minute,
                registration.EndTime.Second);
            registration.StartTime = new DateTime(registration.DateWorked.Year,
                registration.DateWorked.Month,
                registration.DateWorked.Day, registration.StartTime.Hour, registration.StartTime.Minute,
                registration.StartTime.Second);
            if (location != null &&
                (!location.StartTime.IsCompareTime(registration.StartTime) ||
                 !location.EndTime.IsCompareTime(registration.EndTime)))
            {
                registration.Status = RegistrationStatus.BreakShift;
            }
        }
    }

    public static DateTime? GetTimeInTitle(this string title)
    {
        return DateTime.TryParseExact(title,
            "dd/MMM/yyyy",
            CultureInfo.InvariantCulture, DateTimeStyles.None,
            out var time)
            ? time
            : DateTime.MinValue;
    }
}