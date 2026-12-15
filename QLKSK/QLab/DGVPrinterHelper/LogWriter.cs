using System;
using System.IO;
using System.Text;

namespace DGVPrinterHelper;

internal class LogWriter
{
	private static string LogFileName(string name)
	{
		return $"{name}_{DateTime.Now:yyyyMMdd}.Log";
	}

	public static void Write(string from, LogManager.Categories category, string msg, string path, string name)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(DateTime.Now.ToShortDateString().ToString());
		stringBuilder.Append("-");
		stringBuilder.Append(DateTime.Now.ToLongTimeString().ToString());
		stringBuilder.Append(", ");
		stringBuilder.Append(category.ToString().PadRight(6, ' '));
		stringBuilder.Append(",");
		stringBuilder.Append(from.PadRight(13, ' '));
		stringBuilder.Append(",");
		stringBuilder.Append(msg);
		StreamWriter streamWriter = new StreamWriter(path + "\\" + LogFileName(name), append: true);
		streamWriter.WriteLine(stringBuilder.ToString());
		streamWriter.Flush();
		streamWriter.Close();
	}
}
