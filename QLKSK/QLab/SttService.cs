using System;
using System.Data.Common;
using MySql.Data.MySqlClient;

public class SttService
{
	private readonly string _conn;

	public SttService(string conn)
	{
		_conn = conn;
	}

	public string TaoSTTMoi()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_001b: Unknown result type (might be due to invalid IL or missing references)
		//IL_0021: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(_conn);
		try
		{
			((DbConnection)(object)val).Open();
			MySqlCommand val2 = new MySqlCommand("CALL TaoSTTMoi();", val);
			object obj = ((DbCommand)(object)val2).ExecuteScalar();
			return obj.ToString();
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}
}
