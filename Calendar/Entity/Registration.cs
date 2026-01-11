namespace Calendar;

public class Registration
{
    public string Name { get; set; }
    public string Weekday { get; set; }
    public string Shift { get; set; }
    public DateTime StartTime { get; set; }
    public DateTime EndTime { get; set; }
    public DateTime DateWorked { get; set; }
    public int Order
    {
        get
        {
            Random random = new Random();
            return random.Next(1, 100);
        }
    }

    public string ID { get; set; }
    public int Index { get; set; }
    public string Location { get; set; }

    public RegistrationStatus Status { get; set; } = RegistrationStatus.CancelSchedule;
    
    public string ErrorMessage { get; set; }

    public double GetTimeDifference()
    {
        return (EndTime - StartTime).TotalHours;
    }
}

public enum RegistrationStatus
{
    CancelSchedule = 0,
    ValidateFail = 1,
    Ok = 2,
    NotUse = 3,
    ChangeLocation = 4,
    BreakShift = 5,
}