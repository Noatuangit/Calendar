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


}