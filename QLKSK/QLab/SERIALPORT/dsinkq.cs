using System;
using System.CodeDom.Compiler;
using System.Collections;
using System.ComponentModel;
using System.ComponentModel.Design;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Runtime.Serialization;
using System.Xml;
using System.Xml.Schema;
using System.Xml.Serialization;

namespace SERIALPORT;

[Serializable]
[DesignerCategory("code")]
[ToolboxItem(true)]
[XmlSchemaProvider("GetTypedDataSetSchema")]
[XmlRoot("dsinkq")]
[HelpKeyword("vs.data.DataSet")]
public class dsinkq : DataSet
{
	private class tbthongtinDataTable
	{
	}

	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	public delegate void dtinkqRowChangeEventHandler(object sender, dtinkqRowChangeEvent e);

	[Serializable]
	[XmlSchemaProvider("GetTypedTableSchema")]
	public class dtinkqDataTable : TypedTableBase<dtinkqRow>
	{
		private DataColumn columnSTT;

		private DataColumn columnmaxn;

		private DataColumn columnkq;

		private DataColumn columngtbt;

		private DataColumn columndvt;

		private DataColumn columnnhom;

		private DataColumn columnbtmin;

		private DataColumn columnbtmax;

		private DataColumn columnAnhChuKy;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public DataColumn STTColumn => columnSTT;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public DataColumn maxnColumn => columnmaxn;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public DataColumn kqColumn => columnkq;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public DataColumn gtbtColumn => columngtbt;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public DataColumn dvtColumn => columndvt;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public DataColumn nhomColumn => columnnhom;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public DataColumn btminColumn => columnbtmin;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public DataColumn btmaxColumn => columnbtmax;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public DataColumn AnhChuKyColumn => columnAnhChuKy;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		[Browsable(false)]
		public int Count => Rows.Count;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public dtinkqRow this[int index] => (dtinkqRow)Rows[index];

		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public event dtinkqRowChangeEventHandler dtinkqRowChanging;

		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public event dtinkqRowChangeEventHandler dtinkqRowChanged;

		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public event dtinkqRowChangeEventHandler dtinkqRowDeleting;

		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public event dtinkqRowChangeEventHandler dtinkqRowDeleted;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public dtinkqDataTable()
		{
			TableName = "dtinkq";
			BeginInit();
			InitClass();
			EndInit();
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		internal dtinkqDataTable(DataTable table)
		{
			TableName = table.TableName;
			if (table.CaseSensitive != table.DataSet.CaseSensitive)
			{
				CaseSensitive = table.CaseSensitive;
			}
			if (table.Locale.ToString() != table.DataSet.Locale.ToString())
			{
				Locale = table.Locale;
			}
			if (table.Namespace != table.DataSet.Namespace)
			{
				Namespace = table.Namespace;
			}
			Prefix = table.Prefix;
			MinimumCapacity = table.MinimumCapacity;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		protected dtinkqDataTable(SerializationInfo info, StreamingContext context)
			: base(info, context)
		{
			InitVars();
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void AdddtinkqRow(dtinkqRow row)
		{
			Rows.Add(row);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public dtinkqRow AdddtinkqRow(string STT, string maxn, string kq, string gtbt, string dvt, string nhom, string btmin, string btmax, byte[] AnhChuKy)
		{
			dtinkqRow dtinkqRow2 = (dtinkqRow)NewRow();
			object[] itemArray = new object[9] { STT, maxn, kq, gtbt, dvt, nhom, btmin, btmax, AnhChuKy };
			dtinkqRow2.ItemArray = itemArray;
			Rows.Add(dtinkqRow2);
			return dtinkqRow2;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public override DataTable Clone()
		{
			dtinkqDataTable dtinkqDataTable2 = (dtinkqDataTable)base.Clone();
			dtinkqDataTable2.InitVars();
			return dtinkqDataTable2;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		protected override DataTable CreateInstance()
		{
			return new dtinkqDataTable();
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		internal void InitVars()
		{
			columnSTT = Columns["STT"];
			columnmaxn = Columns["maxn"];
			columnkq = Columns["kq"];
			columngtbt = Columns["gtbt"];
			columndvt = Columns["dvt"];
			columnnhom = Columns["nhom"];
			columnbtmin = Columns["btmin"];
			columnbtmax = Columns["btmax"];
			columnAnhChuKy = Columns["AnhChuKy"];
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		private void InitClass()
		{
			columnSTT = new DataColumn("STT", typeof(string), null, MappingType.Element);
			Columns.Add(columnSTT);
			columnmaxn = new DataColumn("maxn", typeof(string), null, MappingType.Element);
			Columns.Add(columnmaxn);
			columnkq = new DataColumn("kq", typeof(string), null, MappingType.Element);
			Columns.Add(columnkq);
			columngtbt = new DataColumn("gtbt", typeof(string), null, MappingType.Element);
			Columns.Add(columngtbt);
			columndvt = new DataColumn("dvt", typeof(string), null, MappingType.Element);
			Columns.Add(columndvt);
			columnnhom = new DataColumn("nhom", typeof(string), null, MappingType.Element);
			Columns.Add(columnnhom);
			columnbtmin = new DataColumn("btmin", typeof(string), null, MappingType.Element);
			Columns.Add(columnbtmin);
			columnbtmax = new DataColumn("btmax", typeof(string), null, MappingType.Element);
			Columns.Add(columnbtmax);
			columnAnhChuKy = new DataColumn("AnhChuKy", typeof(byte[]), null, MappingType.Element);
			Columns.Add(columnAnhChuKy);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public dtinkqRow NewdtinkqRow()
		{
			return (dtinkqRow)NewRow();
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		protected override DataRow NewRowFromBuilder(DataRowBuilder builder)
		{
			return new dtinkqRow(builder);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		protected override Type GetRowType()
		{
			return typeof(dtinkqRow);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		protected override void OnRowChanged(DataRowChangeEventArgs e)
		{
			base.OnRowChanged(e);
			if (dtinkqRowChanged != null)
			{
				dtinkqRowChanged(this, new dtinkqRowChangeEvent((dtinkqRow)e.Row, e.Action));
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		protected override void OnRowChanging(DataRowChangeEventArgs e)
		{
			base.OnRowChanging(e);
			if (dtinkqRowChanging != null)
			{
				dtinkqRowChanging(this, new dtinkqRowChangeEvent((dtinkqRow)e.Row, e.Action));
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		protected override void OnRowDeleted(DataRowChangeEventArgs e)
		{
			base.OnRowDeleted(e);
			if (dtinkqRowDeleted != null)
			{
				dtinkqRowDeleted(this, new dtinkqRowChangeEvent((dtinkqRow)e.Row, e.Action));
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		protected override void OnRowDeleting(DataRowChangeEventArgs e)
		{
			base.OnRowDeleting(e);
			if (dtinkqRowDeleting != null)
			{
				dtinkqRowDeleting(this, new dtinkqRowChangeEvent((dtinkqRow)e.Row, e.Action));
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void RemovedtinkqRow(dtinkqRow row)
		{
			Rows.Remove(row);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public static XmlSchemaComplexType GetTypedTableSchema(XmlSchemaSet xs)
		{
			XmlSchemaComplexType xmlSchemaComplexType = new XmlSchemaComplexType();
			XmlSchemaSequence xmlSchemaSequence = new XmlSchemaSequence();
			dsinkq dsinkq2 = new dsinkq();
			XmlSchemaAny xmlSchemaAny = new XmlSchemaAny();
			xmlSchemaAny.Namespace = "http://www.w3.org/2001/XMLSchema";
			xmlSchemaAny.MinOccurs = 0m;
			xmlSchemaAny.MaxOccurs = decimal.MaxValue;
			xmlSchemaAny.ProcessContents = XmlSchemaContentProcessing.Lax;
			xmlSchemaSequence.Items.Add(xmlSchemaAny);
			XmlSchemaAny xmlSchemaAny2 = new XmlSchemaAny();
			xmlSchemaAny2.Namespace = "urn:schemas-microsoft-com:xml-diffgram-v1";
			xmlSchemaAny2.MinOccurs = 1m;
			xmlSchemaAny2.ProcessContents = XmlSchemaContentProcessing.Lax;
			xmlSchemaSequence.Items.Add(xmlSchemaAny2);
			XmlSchemaAttribute xmlSchemaAttribute = new XmlSchemaAttribute();
			xmlSchemaAttribute.Name = "namespace";
			xmlSchemaAttribute.FixedValue = dsinkq2.Namespace;
			xmlSchemaComplexType.Attributes.Add(xmlSchemaAttribute);
			XmlSchemaAttribute xmlSchemaAttribute2 = new XmlSchemaAttribute();
			xmlSchemaAttribute2.Name = "tableTypeName";
			xmlSchemaAttribute2.FixedValue = "dtinkqDataTable";
			xmlSchemaComplexType.Attributes.Add(xmlSchemaAttribute2);
			xmlSchemaComplexType.Particle = xmlSchemaSequence;
			XmlSchema schemaSerializable = dsinkq2.GetSchemaSerializable();
			if (xs.Contains(schemaSerializable.TargetNamespace))
			{
				MemoryStream memoryStream = new MemoryStream();
				MemoryStream memoryStream2 = new MemoryStream();
				try
				{
					XmlSchema xmlSchema = null;
					schemaSerializable.Write(memoryStream);
					IEnumerator enumerator = xs.Schemas(schemaSerializable.TargetNamespace).GetEnumerator();
					while (enumerator.MoveNext())
					{
						xmlSchema = (XmlSchema)enumerator.Current;
						memoryStream2.SetLength(0L);
						xmlSchema.Write(memoryStream2);
						if (memoryStream.Length == memoryStream2.Length)
						{
							memoryStream.Position = 0L;
							memoryStream2.Position = 0L;
							while (memoryStream.Position != memoryStream.Length && memoryStream.ReadByte() == memoryStream2.ReadByte())
							{
							}
							if (memoryStream.Position == memoryStream.Length)
							{
								return xmlSchemaComplexType;
							}
						}
					}
				}
				finally
				{
					memoryStream?.Close();
					memoryStream2?.Close();
				}
			}
			xs.Add(schemaSerializable);
			return xmlSchemaComplexType;
		}
	}

	public class dtinkqRow : DataRow
	{
		private dtinkqDataTable tabledtinkq;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public string STT
		{
			get
			{
				try
				{
					return (string)base[tabledtinkq.STTColumn];
				}
				catch (InvalidCastException innerException)
				{
					throw new StrongTypingException("The value for column 'STT' in table 'dtinkq' is DBNull.", innerException);
				}
			}
			set
			{
				base[tabledtinkq.STTColumn] = value;
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public string maxn
		{
			get
			{
				try
				{
					return (string)base[tabledtinkq.maxnColumn];
				}
				catch (InvalidCastException innerException)
				{
					throw new StrongTypingException("The value for column 'maxn' in table 'dtinkq' is DBNull.", innerException);
				}
			}
			set
			{
				base[tabledtinkq.maxnColumn] = value;
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public string kq
		{
			get
			{
				try
				{
					return (string)base[tabledtinkq.kqColumn];
				}
				catch (InvalidCastException innerException)
				{
					throw new StrongTypingException("The value for column 'kq' in table 'dtinkq' is DBNull.", innerException);
				}
			}
			set
			{
				base[tabledtinkq.kqColumn] = value;
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public string gtbt
		{
			get
			{
				try
				{
					return (string)base[tabledtinkq.gtbtColumn];
				}
				catch (InvalidCastException innerException)
				{
					throw new StrongTypingException("The value for column 'gtbt' in table 'dtinkq' is DBNull.", innerException);
				}
			}
			set
			{
				base[tabledtinkq.gtbtColumn] = value;
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public string dvt
		{
			get
			{
				try
				{
					return (string)base[tabledtinkq.dvtColumn];
				}
				catch (InvalidCastException innerException)
				{
					throw new StrongTypingException("The value for column 'dvt' in table 'dtinkq' is DBNull.", innerException);
				}
			}
			set
			{
				base[tabledtinkq.dvtColumn] = value;
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public string nhom
		{
			get
			{
				try
				{
					return (string)base[tabledtinkq.nhomColumn];
				}
				catch (InvalidCastException innerException)
				{
					throw new StrongTypingException("The value for column 'nhom' in table 'dtinkq' is DBNull.", innerException);
				}
			}
			set
			{
				base[tabledtinkq.nhomColumn] = value;
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public string btmin
		{
			get
			{
				try
				{
					return (string)base[tabledtinkq.btminColumn];
				}
				catch (InvalidCastException innerException)
				{
					throw new StrongTypingException("The value for column 'btmin' in table 'dtinkq' is DBNull.", innerException);
				}
			}
			set
			{
				base[tabledtinkq.btminColumn] = value;
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public string btmax
		{
			get
			{
				try
				{
					return (string)base[tabledtinkq.btmaxColumn];
				}
				catch (InvalidCastException innerException)
				{
					throw new StrongTypingException("The value for column 'btmax' in table 'dtinkq' is DBNull.", innerException);
				}
			}
			set
			{
				base[tabledtinkq.btmaxColumn] = value;
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public byte[] AnhChuKy
		{
			get
			{
				try
				{
					return (byte[])base[tabledtinkq.AnhChuKyColumn];
				}
				catch (InvalidCastException innerException)
				{
					throw new StrongTypingException("The value for column 'AnhChuKy' in table 'dtinkq' is DBNull.", innerException);
				}
			}
			set
			{
				base[tabledtinkq.AnhChuKyColumn] = value;
			}
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		internal dtinkqRow(DataRowBuilder rb)
			: base(rb)
		{
			tabledtinkq = (dtinkqDataTable)Table;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public bool IsSTTNull()
		{
			return IsNull(tabledtinkq.STTColumn);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void SetSTTNull()
		{
			base[tabledtinkq.STTColumn] = Convert.DBNull;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public bool IsmaxnNull()
		{
			return IsNull(tabledtinkq.maxnColumn);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void SetmaxnNull()
		{
			base[tabledtinkq.maxnColumn] = Convert.DBNull;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public bool IskqNull()
		{
			return IsNull(tabledtinkq.kqColumn);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void SetkqNull()
		{
			base[tabledtinkq.kqColumn] = Convert.DBNull;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public bool IsgtbtNull()
		{
			return IsNull(tabledtinkq.gtbtColumn);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void SetgtbtNull()
		{
			base[tabledtinkq.gtbtColumn] = Convert.DBNull;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public bool IsdvtNull()
		{
			return IsNull(tabledtinkq.dvtColumn);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void SetdvtNull()
		{
			base[tabledtinkq.dvtColumn] = Convert.DBNull;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public bool IsnhomNull()
		{
			return IsNull(tabledtinkq.nhomColumn);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void SetnhomNull()
		{
			base[tabledtinkq.nhomColumn] = Convert.DBNull;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public bool IsbtminNull()
		{
			return IsNull(tabledtinkq.btminColumn);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void SetbtminNull()
		{
			base[tabledtinkq.btminColumn] = Convert.DBNull;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public bool IsbtmaxNull()
		{
			return IsNull(tabledtinkq.btmaxColumn);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void SetbtmaxNull()
		{
			base[tabledtinkq.btmaxColumn] = Convert.DBNull;
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public bool IsAnhChuKyNull()
		{
			return IsNull(tabledtinkq.AnhChuKyColumn);
		}

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public void SetAnhChuKyNull()
		{
			base[tabledtinkq.AnhChuKyColumn] = Convert.DBNull;
		}
	}

	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	public class dtinkqRowChangeEvent : EventArgs
	{
		private dtinkqRow eventRow;

		private DataRowAction eventAction;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public dtinkqRow Row => eventRow;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public DataRowAction Action => eventAction;

		[DebuggerNonUserCode]
		[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
		public dtinkqRowChangeEvent(dtinkqRow row, DataRowAction action)
		{
			eventRow = row;
			eventAction = action;
		}
	}

	private dtinkqDataTable tabledtinkq;

	private SchemaSerializationMode _schemaSerializationMode = SchemaSerializationMode.IncludeSchema;

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Content)]
	public dtinkqDataTable dtinkq => tabledtinkq;

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	public override SchemaSerializationMode SchemaSerializationMode
	{
		get
		{
			return _schemaSerializationMode;
		}
		set
		{
			_schemaSerializationMode = value;
		}
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public new DataTableCollection Tables => base.Tables;

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public new DataRelationCollection Relations => base.Relations;

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	public dsinkq()
	{
		BeginInit();
		InitClass();
		CollectionChangeEventHandler value = SchemaChanged;
		base.Tables.CollectionChanged += value;
		base.Relations.CollectionChanged += value;
		EndInit();
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	protected dsinkq(SerializationInfo info, StreamingContext context)
		: base(info, context, ConstructSchema: false)
	{
		if (IsBinarySerialized(info, context))
		{
			InitVars(initTable: false);
			CollectionChangeEventHandler value = SchemaChanged;
			Tables.CollectionChanged += value;
			Relations.CollectionChanged += value;
			return;
		}
		string s = (string)info.GetValue("XmlSchema", typeof(string));
		if (DetermineSchemaSerializationMode(info, context) == SchemaSerializationMode.IncludeSchema)
		{
			DataSet dataSet = new DataSet();
			dataSet.ReadXmlSchema(new XmlTextReader(new StringReader(s)));
			if (dataSet.Tables["dtinkq"] != null)
			{
				base.Tables.Add(new dtinkqDataTable(dataSet.Tables["dtinkq"]));
			}
			DataSetName = dataSet.DataSetName;
			Prefix = dataSet.Prefix;
			Namespace = dataSet.Namespace;
			Locale = dataSet.Locale;
			CaseSensitive = dataSet.CaseSensitive;
			EnforceConstraints = dataSet.EnforceConstraints;
			Merge(dataSet, preserveChanges: false, MissingSchemaAction.Add);
			InitVars();
		}
		else
		{
			ReadXmlSchema(new XmlTextReader(new StringReader(s)));
		}
		GetSerializationData(info, context);
		CollectionChangeEventHandler value2 = SchemaChanged;
		base.Tables.CollectionChanged += value2;
		Relations.CollectionChanged += value2;
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	protected override void InitializeDerivedDataSet()
	{
		BeginInit();
		InitClass();
		EndInit();
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	public override DataSet Clone()
	{
		dsinkq dsinkq2 = (dsinkq)base.Clone();
		dsinkq2.InitVars();
		dsinkq2.SchemaSerializationMode = SchemaSerializationMode;
		return dsinkq2;
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	protected override bool ShouldSerializeTables()
	{
		return false;
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	protected override bool ShouldSerializeRelations()
	{
		return false;
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	protected override void ReadXmlSerializable(XmlReader reader)
	{
		if (DetermineSchemaSerializationMode(reader) == SchemaSerializationMode.IncludeSchema)
		{
			Reset();
			DataSet dataSet = new DataSet();
			dataSet.ReadXml(reader);
			if (dataSet.Tables["dtinkq"] != null)
			{
				base.Tables.Add(new dtinkqDataTable(dataSet.Tables["dtinkq"]));
			}
			DataSetName = dataSet.DataSetName;
			Prefix = dataSet.Prefix;
			Namespace = dataSet.Namespace;
			Locale = dataSet.Locale;
			CaseSensitive = dataSet.CaseSensitive;
			EnforceConstraints = dataSet.EnforceConstraints;
			Merge(dataSet, preserveChanges: false, MissingSchemaAction.Add);
			InitVars();
		}
		else
		{
			ReadXml(reader);
			InitVars();
		}
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	protected override XmlSchema GetSchemaSerializable()
	{
		MemoryStream memoryStream = new MemoryStream();
		WriteXmlSchema(new XmlTextWriter(memoryStream, null));
		memoryStream.Position = 0L;
		return XmlSchema.Read(new XmlTextReader(memoryStream), null);
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	internal void InitVars()
	{
		InitVars(initTable: true);
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	internal void InitVars(bool initTable)
	{
		tabledtinkq = (dtinkqDataTable)base.Tables["dtinkq"];
		if (initTable && tabledtinkq != null)
		{
			tabledtinkq.InitVars();
		}
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	private void InitClass()
	{
		DataSetName = "dsinkq";
		Prefix = "";
		Namespace = "http://tempuri.org/dsinkq.xsd";
		EnforceConstraints = true;
		SchemaSerializationMode = SchemaSerializationMode.IncludeSchema;
		tabledtinkq = new dtinkqDataTable();
		base.Tables.Add(tabledtinkq);
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	private bool ShouldSerializedtinkq()
	{
		return false;
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	private void SchemaChanged(object sender, CollectionChangeEventArgs e)
	{
		if (e.Action == CollectionChangeAction.Remove)
		{
			InitVars();
		}
	}

	[DebuggerNonUserCode]
	[GeneratedCode("System.Data.Design.TypedDataSetGenerator", "18.0.0.0")]
	public static XmlSchemaComplexType GetTypedDataSetSchema(XmlSchemaSet xs)
	{
		dsinkq dsinkq2 = new dsinkq();
		XmlSchemaComplexType xmlSchemaComplexType = new XmlSchemaComplexType();
		XmlSchemaSequence xmlSchemaSequence = new XmlSchemaSequence();
		XmlSchemaAny xmlSchemaAny = new XmlSchemaAny();
		xmlSchemaAny.Namespace = dsinkq2.Namespace;
		xmlSchemaSequence.Items.Add(xmlSchemaAny);
		xmlSchemaComplexType.Particle = xmlSchemaSequence;
		XmlSchema schemaSerializable = dsinkq2.GetSchemaSerializable();
		if (xs.Contains(schemaSerializable.TargetNamespace))
		{
			MemoryStream memoryStream = new MemoryStream();
			MemoryStream memoryStream2 = new MemoryStream();
			try
			{
				XmlSchema xmlSchema = null;
				schemaSerializable.Write(memoryStream);
				IEnumerator enumerator = xs.Schemas(schemaSerializable.TargetNamespace).GetEnumerator();
				while (enumerator.MoveNext())
				{
					xmlSchema = (XmlSchema)enumerator.Current;
					memoryStream2.SetLength(0L);
					xmlSchema.Write(memoryStream2);
					if (memoryStream.Length == memoryStream2.Length)
					{
						memoryStream.Position = 0L;
						memoryStream2.Position = 0L;
						while (memoryStream.Position != memoryStream.Length && memoryStream.ReadByte() == memoryStream2.ReadByte())
						{
						}
						if (memoryStream.Position == memoryStream.Length)
						{
							return xmlSchemaComplexType;
						}
					}
				}
			}
			finally
			{
				memoryStream?.Close();
				memoryStream2?.Close();
			}
		}
		xs.Add(schemaSerializable);
		return xmlSchemaComplexType;
	}
}
