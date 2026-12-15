using System;
using System.Runtime.InteropServices;

namespace YourAppNamespace;

public class SerialRaw
{
	private const uint GENERIC_READ = 2147483648u;

	private const uint GENERIC_WRITE = 1073741824u;

	private const uint OPEN_EXISTING = 3u;

	public IntPtr Handle { get; private set; }

	[DllImport("kernel32.dll", SetLastError = true)]
	private static extern IntPtr CreateFile(string lpFileName, uint dwDesiredAccess, uint dwShareMode, IntPtr lpSecurityAttributes, uint dwCreationDisposition, uint dwFlagsAndAttributes, IntPtr hTemplateFile);

	[DllImport("kernel32.dll")]
	private static extern bool CloseHandle(IntPtr hObject);

	public bool Open(string portName)
	{
		string lpFileName = "\\\\.\\\\" + portName;
		Handle = CreateFile(lpFileName, 3221225472u, 0u, IntPtr.Zero, 3u, 0u, IntPtr.Zero);
		return Handle != (IntPtr)(-1);
	}

	public void Close()
	{
		if (Handle != IntPtr.Zero && Handle != (IntPtr)(-1))
		{
			CloseHandle(Handle);
		}
	}
}
