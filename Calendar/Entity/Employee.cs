using System.Text.RegularExpressions;

namespace Calendar;

public class Employee
{
    public string ID { get; set; }
    public string Location { get; set; }

    public string Name { get; set; }

    public int Salary { get; set; }

    public string Ban { get; set; }

    public List<string> BanList => string.IsNullOrEmpty(Ban)
        ? new List<string>()
        : Ban.Split(',', StringSplitOptions.RemoveEmptyEntries).ToList();

    public string Allowance { get; set; }

    private Regex regex = new(
        @"(Dưới|Từ|Trên)\s*(\d+)h(?:-(\d+)h)?[^\d]*(\d+)k",
        RegexOptions.IgnoreCase
    );

    public int GetAllowance(double hoursWorkContinuous)
    {
        int money = 0;
        foreach (Match m in regex.Matches(Allowance))
        {
            string type = m.Groups[1].Value;
            int fromHour = int.Parse(m.Groups[2].Value);
            int? toHour = m.Groups[3].Success
                ? int.Parse(m.Groups[3].Value)
                : null;

            int allowanceMoney = int.Parse(m.Groups[4].Value) * 1000;

            if (type.Equals("Từ", StringComparison.OrdinalIgnoreCase))
            {
                if (hoursWorkContinuous >= fromHour &&
                    toHour.HasValue &&
                    hoursWorkContinuous <= toHour.Value)
                {
                    money = allowanceMoney;
                    break;
                }
            }
            else if (type.Equals("Trên", StringComparison.OrdinalIgnoreCase))
            {
                if (hoursWorkContinuous > fromHour)
                {
                    money = allowanceMoney;
                    break;
                }
            }
        }

        return money;
    }
}