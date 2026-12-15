using System;
using System.Diagnostics;

namespace DGVPrinterHelper;

internal class LogManager
{
	public enum Categories
	{
		Info = 1,
		Warning,
		Error,
		Exception
	}

	private string basepath;

	private string logheader;

	private int useFrame = 1;

	public string BasePath
	{
		get
		{
			return basepath;
		}
		set
		{
			basepath = value;
		}
	}

	public string LogNameHeader
	{
		get
		{
			return logheader;
		}
		set
		{
			logheader = value;
		}
	}

	public LogManager(string userbasepath, string userlogname)
	{
		BasePath = (string.IsNullOrEmpty(userbasepath) ? "." : userbasepath);
		LogNameHeader = (string.IsNullOrEmpty(userlogname) ? "MsgLog" : userlogname);
		Log(Categories.Info, "********************* New Trace *********************");
	}

	public void Log(Categories category, string msg)
	{
		StackTrace stackTrace = new StackTrace();
		string name = stackTrace.GetFrame(useFrame).GetMethod().Name;
		LogWriter.Write(name, category, msg, BasePath, LogNameHeader);
		useFrame = 1;
	}

	public void LogInfoMsg(string msg)
	{
		useFrame++;
		Log(Categories.Info, msg);
	}

	public void LogErrorMsg(string msg)
	{
		useFrame++;
		Log(Categories.Error, msg);
	}

	public void Log(Exception ex)
	{
		useFrame++;
		Log(Categories.Exception, $"{ex.Message} from {ex.Source}");
	}
}
