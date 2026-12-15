using System;
using System.Data.Common;
using MySql.Data.MySqlClient;

public class XoaID
{
	private readonly string _conn;

	public XoaID(string conn)
	{
		_conn = conn;
	}

	public string TaolaiID()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_001b: Unknown result type (might be due to invalid IL or missing references)
		//IL_0021: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(_conn);
		try
		{
			((DbConnection)(object)val).Open();
			MySqlCommand val2 = new MySqlCommand("CALL XoaID();", val);
			object obj = ((DbCommand)(object)val2).ExecuteScalar();
			return obj.ToString();
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}
}
