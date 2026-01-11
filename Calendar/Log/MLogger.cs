using System.Globalization;
using System.IO;
using NLog;
using NLog.Config;

namespace Calendar;

public class MLogger
{
    private readonly NLog.Logger _logger;
    private MLogger()
    {
        LogManager.Configuration = new XmlLoggingConfiguration(Path.Combine(AppContext.BaseDirectory, "Log", "NLog.config"));
        _logger = LogManager.GetCurrentClassLogger();
    }
    private static MLogger _istanceMaverickLogger;

    public static MLogger GetInstance()
    {
        return _istanceMaverickLogger ??= new MLogger();
    }

    public enum LogLevel
    {
        Debug,
        Info,
        Warn,
        Error,
        Fatal
    }

    public void Debug(string msg)
    {
        WriteLog(msg, LogLevel.Debug);
    }

    public void Info(string msg)
    {
        WriteLog(msg, LogLevel.Info);
    }

    public void Warn(string msg)
    {
        WriteLog(msg, LogLevel.Warn);
    }

    public void Warn(string msg, Exception err)
    {
        WriteLog(msg, LogLevel.Warn, err);
    }

    public void Error(string msg)
    {
        WriteLog(msg, LogLevel.Error);
    }

    public void Error(string msg, Exception err)
    {
        WriteLog(msg, LogLevel.Error, err);
    }

    public void Fatal(string msg)
    {
        WriteLog(msg, LogLevel.Fatal);
    }

    public void Fatal(string msg, Exception err)
    {
        WriteLog(msg, LogLevel.Fatal, err);
    }

    public void TraceEmptyLine()
    {
        WriteLog(string.Empty, LogLevel.Info);
    }
    
    private void WriteLog(string msg, LogLevel level, Exception e = null)
    {
        var ei = new LogEventInfo(Level(level), _logger.Name, CultureInfo.CurrentCulture, msg, null, e)
        {
            TimeStamp = DateTime.Now,
            Level = Level(level)
        };

        _logger.Log(ei);
    }

    private NLog.LogLevel Level(LogLevel logLevel)
    {
        return logLevel switch
        {
            LogLevel.Debug => NLog.LogLevel.Debug,
            LogLevel.Info => NLog.LogLevel.Info,
            LogLevel.Warn => NLog.LogLevel.Warn,
            LogLevel.Error => NLog.LogLevel.Error,
            LogLevel.Fatal => NLog.LogLevel.Fatal,
            _ => NLog.LogLevel.Info,
        };
    }
}