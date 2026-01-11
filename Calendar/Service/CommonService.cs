namespace Calendar;

public class CommonService
{
    List<Location> locations = new List<Location>();
    List<Employee> employees = new List<Employee>();
    List<Holiday> holidays = new List<Holiday>();
    List<String> weekdays = new List<String> { "Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7", "Chủ Nhật" };
    List<String> TitleSalary = new List<String> { "Tổng số giờ trong tháng", "Số ca phụ cấp (20k/ca)", "Tổng tiền lương trong tháng", "Tổng tiền phụ cấp trong tháng", "Thưởng", "Tổng tiền thực nhận", "Đã chi" , "Còn lại" , "Tháng"};
    List<(string day, string shift)> NoRegistration = new List<(string day, string shift)>();
    List<Registration> RegistrationWrong = new List<Registration>();
   
    private MLogger _logger;

    public CommonService()
    {
        (employees, locations, holidays) = ReadExcelUtils.ReadFileInternal();
        _logger = MLogger.GetInstance();
    }

    public void ExecuteMainCalendarService(string path, DateTime? date)
    {
        var employeesDic = employees.GroupBy(i => i.Location).ToDictionary(i => i.Key,
            i => i.GroupBy(i => i.ID).ToDictionary(i => i.Key, i => i.First()));
        var locationDic = locations.GroupBy(i => i.LocationId).ToDictionary(i => i.Key,
            i => i.GroupBy(i => i.Shift).ToDictionary(i => i.Key, i => i.First()));
        var (filePath, registrations) = ReadExcelUtils.ReadFile(path, employees, locations, date, RegistrationWrong);
        var registrationDic = registrations.GroupBy(i => i.Weekday) .ToDictionary(i => i.Key, i => i.ToList());
        var listCalendar = new List<WorkCalendar>();
        foreach (var (locationId, shiftLocation) in locationDic)
        {
            // if(locationId.EqualsIgnoreCase("PBC")) continue;
            if (employeesDic.TryGetValue(locationId, out var _))
            {
                foreach (var weekday in weekdays)
                {
                    #region OLD LOGIC
                    // foreach (var (shift, location) in shiftLocation)
                    // {
                    //     if (registrationDic.TryGetValue(weekday, out var registration))
                    //     {
                    //        var selected = registration.Where(i => i.Location.EqualsIgnoreCase(locationId)).Where(i => i.Shift.EqualsIgnoreCase(shift)).DistinctBy(i => i.ID)
                    //            .Take(2).ToList();
                    //        selected.ForEach(i => i.Status = RegistrationStatus.Ok);
                    //        listCalendar.Add(new  WorkCalendar
                    //        {
                    //            Location = location.LocationId,
                    //            Registrations = selected,
                    //            WeekDay = weekday,
                    //            Shift = shift,
                    //            WorkDate = registration.FirstOrDefault().DateWorked,
                    //        });
                    //     }
                    //     else
                    //     {
                    //         _logger.Warn($"No registration in {weekday}");
                    //         NoRegistration.Add((weekday, shift));
                    //     }
                    // }
                    #endregion

                    #region NEW LOGIC

                    if (registrationDic.TryGetValue(weekday, out var registration))
                    {
                        listCalendar.AddRange(registration.Where(i => i.Location.EqualsIgnoreCase(locationId)).ToList().GetRegistrationInWeekDayAndShift(weekday, shiftLocation,date, locationId, employees));
                    }
                    #endregion
                }
            }
        }
        
        ReadExcelUtils.WriteCalendar(filePath, employees, date, weekdays, listCalendar ,locationDic, registrationDic.SelectMany(i => i.Value).ToList());
            
    }

    public void ExecuteMainSalaryService(string folder, DateTime? startTime, DateTime? endTime)
    {
           var (filePath, registrations) = ReadExcelUtils.ReadFileCalendar(folder, employees, startTime, endTime);
           ReadExcelUtils.WriteSalary(filePath, registrations,TitleSalary,employees,startTime,endTime,holidays);
    }
}