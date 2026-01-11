namespace Calendar;

public class WorkCalendar
{
    public string Shift { get; set; }
    
    public DateTime WorkDate { get; set; }
    
    public string Location { get; set; }
    
    public string WeekDay { get; set; }

    public List<Registration> Registrations { get; set; } = new List<Registration>();
}