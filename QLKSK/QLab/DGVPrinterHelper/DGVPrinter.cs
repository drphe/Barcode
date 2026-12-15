using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using System.Windows.Forms.VisualStyles;

namespace DGVPrinterHelper;

public class DGVPrinter
{
	public enum Alignment
	{
		NotSet,
		Left,
		Right,
		Center
	}

	public enum Location
	{
		Header,
		Footer,
		Absolute
	}

	public enum SizeType
	{
		CellSize,
		StringSize,
		Porportional
	}

	public enum PrintLocation
	{
		All,
		FirstOnly,
		LastOnly,
		None
	}

	private enum paging
	{
		keepgoing,
		outofroom,
		datachange
	}

	public class ImbeddedImage
	{
		public Image theImage { get; set; }

		public Alignment ImageAlignment { get; set; }

		public Location ImageLocation { get; set; }

		public int ImageX { get; set; }

		public int ImageY { get; set; }

		internal Point upperleft(int pagewidth, int pageheight, Margins margins)
		{
			int num = 0;
			int num2 = 0;
			if (ImageLocation == Location.Absolute)
			{
				return new Point(ImageX, ImageY);
			}
			return new Point(y: ImageLocation switch
			{
				Location.Header => margins.Top, 
				Location.Footer => pageheight - theImage.Height - margins.Bottom, 
				_ => throw new ArgumentException($"Unkown value: {ImageLocation}"), 
			}, x: ImageAlignment switch
			{
				Alignment.Left => margins.Left, 
				Alignment.Center => pagewidth / 2 - theImage.Width / 2 + margins.Left, 
				Alignment.Right => pagewidth - theImage.Width + margins.Left, 
				Alignment.NotSet => ImageX, 
				_ => throw new ArgumentException($"Unkown value: {ImageAlignment}"), 
			});
		}
	}

	private class PageDef
	{
		public List<int> columnindex;

		public List<object> colstoprint;

		public List<float> colwidths;

		public List<float> colwidthsoverride;

		public float coltotalwidth;

		public Margins margins;

		private int pageWidth;

		public int printWidth => pageWidth - margins.Left - margins.Right;

		public PageDef(Margins m, int count, int pagewidth)
		{
			columnindex = new List<int>(count);
			colstoprint = new List<object>(count);
			colwidths = new List<float>(count);
			colwidthsoverride = new List<float>(count);
			coltotalwidth = 0f;
			margins = (Margins)m.Clone();
			pageWidth = pagewidth;
		}
	}

	public class PrintDialogSettingsClass
	{
		public bool AllowSelection = true;

		public bool AllowSomePages = true;

		public bool AllowCurrentPage = true;

		public bool AllowPrintToFile = false;

		public bool ShowHelp = true;

		public bool ShowNetwork = true;

		public bool UseEXDialog = true;
	}

	public class rowdata
	{
		public DataGridViewRow row = null;

		public float height = 0f;

		public bool pagebreak = false;

		public bool splitrow = false;
	}

	public enum RowHeightSetting
	{
		DataHeight,
		CellHeight
	}

	public enum ColumnWidthSetting
	{
		DataWidth,
		CellWidth,
		Porportional
	}

	public IList<ImbeddedImage> ImbeddedImageList = new List<ImbeddedImage>();

	private IList<PageDef> pagesets;

	private int currentpageset = 0;

	private DataGridView dgv = null;

	private PrintDocument printDoc = null;

	private LogManager Logger = null;

	private bool EmbeddedPrinting = false;

	private List<rowdata> rowstoprint;

	private IList colstoprint;

	private int lastrowprinted = -1;

	private int currentrow = -1;

	private int fromPage = 0;

	private int toPage = -1;

	private const int maxPages = int.MaxValue;

	private int pageHeight = 0;

	private float staticheight = 0f;

	private float rowstartlocation = 0f;

	private int pageWidth = 0;

	private int printWidth = 0;

	private float rowheaderwidth = 0f;

	private int CurrentPage = 0;

	private int totalpages;

	private PrintRange printRange;

	private float footerHeight = 0f;

	private float pagenumberHeight = 0f;

	private float colheaderheight = 0f;

	private List<float> colwidths;

	protected bool enablelogging;

	protected Form _Owner = null;

	protected double _PrintPreviewZoom = 1.0;

	private PrintDialogSettingsClass printDialogSettings = new PrintDialogSettingsClass();

	private string printerName;

	private Icon ppvIcon = null;

	private PrintPreviewDialog previewdialog = null;

	private bool printHeader = true;

	private bool printFooter = true;

	private bool? printColumnHeaders;

	private bool? printRowHeaders = false;

	private bool keepRowsTogether = true;

	private float keeprowstogethertolerance = 15f;

	private bool overridetitleformat = false;

	private float titleheight = 0f;

	private string title;

	private string docName;

	private Font titlefont;

	private Color titlecolor;

	private StringFormat titleformat;

	private PrintLocation titleprint = PrintLocation.All;

	private float titlespacing;

	private Brush titlebackground;

	private Pen titleborder;

	private bool overridesubtitleformat = false;

	private float subtitleheight = 0f;

	private string subtitle;

	private Font subtitlefont;

	private Color subtitlecolor;

	private StringFormat subtitleformat;

	private PrintLocation subtitleprint = PrintLocation.All;

	private float subtitlespacing;

	private Brush subtitlebackground;

	private Pen subtitleborder;

	private bool overridefooterformat = false;

	private string footer;

	private Font footerfont;

	private Color footercolor;

	private StringFormat footerformat;

	private float footerspacing;

	private PrintLocation footerprint = PrintLocation.All;

	private Brush footerbackground;

	private Pen footerborder;

	private bool overridepagenumberformat = false;

	private bool pageno = true;

	private Font pagenofont;

	private Color pagenocolor;

	private StringFormat pagenumberformat;

	private bool pagenumberontop = false;

	private bool pagenumberonseparateline = false;

	private bool showtotalpagenumber = false;

	private string pageseparator = " of ";

	private string pagetext = "Page ";

	private string parttext = " - Part ";

	private PrintLocation pagenumberprint = PrintLocation.All;

	private DataGridViewCellStyle rowheaderstyle;

	private StringFormat rowheadercellformat = null;

	private string rowheadercelldefaulttext = "\t";

	private Dictionary<string, DataGridViewCellStyle> columnheaderstyles = new Dictionary<string, DataGridViewCellStyle>();

	private StringFormat columnheadercellformat = null;

	private StringAlignment headercellalignment;

	private StringFormatFlags headercellformatflags;

	private StringFormat cellformat = null;

	private StringAlignment cellalignment;

	private StringFormatFlags cellformatflags;

	private List<float> colwidthsoverride = new List<float>();

	private Dictionary<string, float> publicwidthoverrides = new Dictionary<string, float>();

	private Dictionary<string, DataGridViewCellStyle> colstyles = new Dictionary<string, DataGridViewCellStyle>();

	private Dictionary<string, DataGridViewCellStyle> altrowcolstyles = new Dictionary<string, DataGridViewCellStyle>();

	private List<int> fixedcolumns = new List<int>();

	private List<string> fixedcolumnnames = new List<string>();

	private List<string> hidecolumns = new List<string>();

	private object oldvalue = null;

	private string breakonvaluechange;

	private bool porportionalcolumns = false;

	private Alignment tablealignment = Alignment.NotSet;

	private RowHeightSetting _rowheight = RowHeightSetting.DataHeight;

	private ColumnWidthSetting _rowwidth = ColumnWidthSetting.CellWidth;

	public bool EnableLogging
	{
		get
		{
			return enablelogging;
		}
		set
		{
			enablelogging = value;
			if (enablelogging)
			{
				Logger = new LogManager(".", "DGVPrinter");
			}
		}
	}

	public string LogDirectory
	{
		get
		{
			if (Logger != null)
			{
				return Logger.BasePath;
			}
			return null;
		}
		set
		{
			if (Logger == null)
			{
				EnableLogging = true;
			}
			Logger.BasePath = value;
		}
	}

	public Form Owner
	{
		get
		{
			return _Owner;
		}
		set
		{
			_Owner = value;
		}
	}

	public double PrintPreviewZoom
	{
		get
		{
			return _PrintPreviewZoom;
		}
		set
		{
			_PrintPreviewZoom = value;
		}
	}

	public PrinterSettings PrintSettings => printDoc.PrinterSettings;

	public PrintDialogSettingsClass PrintDialogSettings => printDialogSettings;

	public string PrinterName
	{
		get
		{
			return printerName;
		}
		set
		{
			printerName = value;
		}
	}

	public PrintDocument printDocument
	{
		get
		{
			return printDoc;
		}
		set
		{
			printDoc = value;
		}
	}

	public Icon PreviewDialogIcon
	{
		get
		{
			return ppvIcon;
		}
		set
		{
			ppvIcon = value;
		}
	}

	public PrintPreviewDialog PreviewDialog
	{
		get
		{
			return previewdialog;
		}
		set
		{
			previewdialog = value;
		}
	}

	public bool PrintHeader
	{
		get
		{
			return printHeader;
		}
		set
		{
			printHeader = value;
		}
	}

	private float HeaderHeight
	{
		get
		{
			float num = 0f;
			num += TitleHeight + SubTitleHeight;
			if (PrintColumnHeaders.Value)
			{
				num += colheaderheight;
			}
			return num;
		}
	}

	public bool PrintFooter
	{
		get
		{
			return printFooter;
		}
		set
		{
			printFooter = value;
		}
	}

	public bool? PrintColumnHeaders
	{
		get
		{
			return printColumnHeaders;
		}
		set
		{
			printColumnHeaders = value;
		}
	}

	public bool? PrintRowHeaders
	{
		get
		{
			return printRowHeaders;
		}
		set
		{
			printRowHeaders = value;
		}
	}

	public bool KeepRowsTogether
	{
		get
		{
			return keepRowsTogether;
		}
		set
		{
			keepRowsTogether = value;
		}
	}

	public float KeepRowsTogetherTolerance
	{
		get
		{
			return keeprowstogethertolerance;
		}
		set
		{
			keeprowstogethertolerance = value;
		}
	}

	public string Title
	{
		get
		{
			return title;
		}
		set
		{
			title = value;
			if (docName == null)
			{
				printDoc.DocumentName = value;
			}
		}
	}

	public string DocName
	{
		get
		{
			return docName;
		}
		set
		{
			printDoc.DocumentName = value;
			docName = value;
		}
	}

	public Font TitleFont
	{
		get
		{
			return titlefont;
		}
		set
		{
			titlefont = value;
		}
	}

	public Color TitleColor
	{
		get
		{
			return titlecolor;
		}
		set
		{
			titlecolor = value;
		}
	}

	public StringFormat TitleFormat
	{
		get
		{
			return titleformat;
		}
		set
		{
			titleformat = value;
			overridetitleformat = true;
		}
	}

	public StringAlignment TitleAlignment
	{
		get
		{
			return titleformat.Alignment;
		}
		set
		{
			titleformat.Alignment = value;
			overridetitleformat = true;
		}
	}

	public StringFormatFlags TitleFormatFlags
	{
		get
		{
			return titleformat.FormatFlags;
		}
		set
		{
			titleformat.FormatFlags = value;
			overridetitleformat = true;
		}
	}

	public PrintLocation TitlePrint
	{
		get
		{
			return titleprint;
		}
		set
		{
			titleprint = value;
		}
	}

	private float TitleHeight
	{
		get
		{
			if (TitlePrint == PrintLocation.All)
			{
				return titleheight + titlespacing;
			}
			if (PrintLocation.FirstOnly == TitlePrint && 1 == CurrentPage)
			{
				return titleheight + titlespacing;
			}
			if (PrintLocation.LastOnly == TitlePrint && totalpages == CurrentPage)
			{
				return titleheight + titlespacing;
			}
			return 0f;
		}
	}

	public float TitleSpacing
	{
		get
		{
			return titlespacing;
		}
		set
		{
			titlespacing = value;
		}
	}

	public Brush TitleBackground
	{
		get
		{
			return titlebackground;
		}
		set
		{
			titlebackground = value;
		}
	}

	public Pen TitleBorder
	{
		get
		{
			return titleborder;
		}
		set
		{
			titleborder = value;
		}
	}

	public string SubTitle
	{
		get
		{
			return subtitle;
		}
		set
		{
			subtitle = value;
		}
	}

	public Font SubTitleFont
	{
		get
		{
			return subtitlefont;
		}
		set
		{
			subtitlefont = value;
		}
	}

	public Color SubTitleColor
	{
		get
		{
			return subtitlecolor;
		}
		set
		{
			subtitlecolor = value;
		}
	}

	public StringFormat SubTitleFormat
	{
		get
		{
			return subtitleformat;
		}
		set
		{
			subtitleformat = value;
			overridesubtitleformat = true;
		}
	}

	public StringAlignment SubTitleAlignment
	{
		get
		{
			return subtitleformat.Alignment;
		}
		set
		{
			subtitleformat.Alignment = value;
			overridesubtitleformat = true;
		}
	}

	public StringFormatFlags SubTitleFormatFlags
	{
		get
		{
			return subtitleformat.FormatFlags;
		}
		set
		{
			subtitleformat.FormatFlags = value;
			overridesubtitleformat = true;
		}
	}

	public PrintLocation SubTitlePrint
	{
		get
		{
			return subtitleprint;
		}
		set
		{
			subtitleprint = value;
		}
	}

	private float SubTitleHeight
	{
		get
		{
			if (SubTitlePrint == PrintLocation.All)
			{
				return subtitleheight + subtitlespacing;
			}
			if (PrintLocation.FirstOnly == SubTitlePrint && 1 == CurrentPage)
			{
				return subtitleheight + subtitlespacing;
			}
			if (PrintLocation.LastOnly == SubTitlePrint && totalpages == CurrentPage)
			{
				return subtitleheight + subtitlespacing;
			}
			return 0f;
		}
	}

	public float SubTitleSpacing
	{
		get
		{
			return subtitlespacing;
		}
		set
		{
			subtitlespacing = value;
		}
	}

	public Brush SubTitleBackground
	{
		get
		{
			return subtitlebackground;
		}
		set
		{
			subtitlebackground = value;
		}
	}

	public Pen SubTitleBorder
	{
		get
		{
			return subtitleborder;
		}
		set
		{
			subtitleborder = value;
		}
	}

	public string Footer
	{
		get
		{
			return footer;
		}
		set
		{
			footer = value;
		}
	}

	public Font FooterFont
	{
		get
		{
			return footerfont;
		}
		set
		{
			footerfont = value;
		}
	}

	public Color FooterColor
	{
		get
		{
			return footercolor;
		}
		set
		{
			footercolor = value;
		}
	}

	public StringFormat FooterFormat
	{
		get
		{
			return footerformat;
		}
		set
		{
			footerformat = value;
			overridefooterformat = true;
		}
	}

	public StringAlignment FooterAlignment
	{
		get
		{
			return footerformat.Alignment;
		}
		set
		{
			footerformat.Alignment = value;
			overridefooterformat = true;
		}
	}

	public StringFormatFlags FooterFormatFlags
	{
		get
		{
			return footerformat.FormatFlags;
		}
		set
		{
			footerformat.FormatFlags = value;
			overridefooterformat = true;
		}
	}

	public float FooterSpacing
	{
		get
		{
			return footerspacing;
		}
		set
		{
			footerspacing = value;
		}
	}

	public PrintLocation FooterPrint
	{
		get
		{
			return footerprint;
		}
		set
		{
			footerprint = value;
		}
	}

	private float FooterHeight
	{
		get
		{
			float num = 0f;
			if (FooterPrint == PrintLocation.All || (PrintLocation.FirstOnly == FooterPrint && 1 == CurrentPage) || (PrintLocation.LastOnly == FooterPrint && totalpages == CurrentPage))
			{
				num += footerHeight + FooterSpacing;
			}
			return num;
		}
	}

	public Brush FooterBackground
	{
		get
		{
			return footerbackground;
		}
		set
		{
			footerbackground = value;
		}
	}

	public Pen FooterBorder
	{
		get
		{
			return footerborder;
		}
		set
		{
			footerborder = value;
		}
	}

	public bool PageNumbers
	{
		get
		{
			return pageno;
		}
		set
		{
			pageno = value;
		}
	}

	public Font PageNumberFont
	{
		get
		{
			return pagenofont;
		}
		set
		{
			pagenofont = value;
		}
	}

	public Color PageNumberColor
	{
		get
		{
			return pagenocolor;
		}
		set
		{
			pagenocolor = value;
		}
	}

	public StringFormat PageNumberFormat
	{
		get
		{
			return pagenumberformat;
		}
		set
		{
			pagenumberformat = value;
			overridepagenumberformat = true;
		}
	}

	public StringAlignment PageNumberAlignment
	{
		get
		{
			return pagenumberformat.Alignment;
		}
		set
		{
			pagenumberformat.Alignment = value;
			overridepagenumberformat = true;
		}
	}

	public StringFormatFlags PageNumberFormatFlags
	{
		get
		{
			return pagenumberformat.FormatFlags;
		}
		set
		{
			pagenumberformat.FormatFlags = value;
			overridepagenumberformat = true;
		}
	}

	public bool PageNumberInHeader
	{
		get
		{
			return pagenumberontop;
		}
		set
		{
			pagenumberontop = value;
		}
	}

	public bool PageNumberOnSeparateLine
	{
		get
		{
			return pagenumberonseparateline;
		}
		set
		{
			pagenumberonseparateline = value;
		}
	}

	public bool ShowTotalPageNumber
	{
		get
		{
			return showtotalpagenumber;
		}
		set
		{
			showtotalpagenumber = value;
		}
	}

	public string PageSeparator
	{
		get
		{
			return pageseparator;
		}
		set
		{
			pageseparator = value;
		}
	}

	public string PageText
	{
		get
		{
			return pagetext;
		}
		set
		{
			pagetext = value;
		}
	}

	public string PartText
	{
		get
		{
			return parttext;
		}
		set
		{
			parttext = value;
		}
	}

	public PrintLocation PageNumberPrint
	{
		get
		{
			return pagenumberprint;
		}
		set
		{
			pagenumberprint = value;
		}
	}

	private float PageNumberHeight
	{
		get
		{
			if (PageNumberPrint == PrintLocation.All || (PrintLocation.FirstOnly == PageNumberPrint && 1 == CurrentPage) || (PrintLocation.LastOnly == PageNumberPrint && totalpages == CurrentPage))
			{
				if (pagenumberonseparateline)
				{
					return pagenumberHeight;
				}
				if (pagenumberontop && 0f == TitleHeight && 0f == SubTitleHeight)
				{
					return pagenumberHeight;
				}
				if (!pagenumberontop && 0f == FooterHeight)
				{
					return footerspacing + pagenumberHeight;
				}
			}
			return 0f;
		}
	}

	public DataGridViewCellStyle RowHeaderCellStyle
	{
		get
		{
			return rowheaderstyle;
		}
		set
		{
			rowheaderstyle = value;
		}
	}

	public string RowHeaderCellDefaultText
	{
		get
		{
			return rowheadercelldefaulttext;
		}
		set
		{
			rowheadercelldefaulttext = value;
		}
	}

	public Dictionary<string, DataGridViewCellStyle> ColumnHeaderStyles => columnheaderstyles;

	public StringAlignment HeaderCellAlignment
	{
		get
		{
			return headercellalignment;
		}
		set
		{
			headercellalignment = value;
		}
	}

	public StringFormatFlags HeaderCellFormatFlags
	{
		get
		{
			return headercellformatflags;
		}
		set
		{
			headercellformatflags = value;
		}
	}

	public StringAlignment CellAlignment
	{
		get
		{
			return cellalignment;
		}
		set
		{
			cellalignment = value;
		}
	}

	public StringFormatFlags CellFormatFlags
	{
		get
		{
			return cellformatflags;
		}
		set
		{
			cellformatflags = value;
		}
	}

	public Dictionary<string, float> ColumnWidths => publicwidthoverrides;

	public Dictionary<string, DataGridViewCellStyle> ColumnStyles => colstyles;

	public Dictionary<string, DataGridViewCellStyle> AlternatingRowColumnStyles => altrowcolstyles;

	public List<string> FixedColumns => fixedcolumnnames;

	public List<string> HideColumns => hidecolumns;

	public string BreakOnValueChange
	{
		get
		{
			return breakonvaluechange;
		}
		set
		{
			breakonvaluechange = value;
		}
	}

	public Margins PrintMargins
	{
		get
		{
			return PageSettings.Margins;
		}
		set
		{
			PageSettings.Margins = value;
		}
	}

	public PageSettings PageSettings => printDoc.DefaultPageSettings;

	public bool PorportionalColumns
	{
		get
		{
			return porportionalcolumns;
		}
		set
		{
			porportionalcolumns = value;
			if (porportionalcolumns)
			{
				ColumnWidth = ColumnWidthSetting.Porportional;
			}
			else
			{
				ColumnWidth = ColumnWidthSetting.CellWidth;
			}
		}
	}

	public Alignment TableAlignment
	{
		get
		{
			return tablealignment;
		}
		set
		{
			tablealignment = value;
		}
	}

	public RowHeightSetting RowHeight
	{
		get
		{
			return _rowheight;
		}
		set
		{
			_rowheight = value;
		}
	}

	public ColumnWidthSetting ColumnWidth
	{
		get
		{
			return _rowwidth;
		}
		set
		{
			_rowwidth = value;
			if (value == ColumnWidthSetting.Porportional)
			{
				porportionalcolumns = true;
			}
			else
			{
				porportionalcolumns = false;
			}
		}
	}

	public event CellOwnerDrawEventHandler OwnerDraw;

	public StringFormat GetRowHeaderCellFormat(DataGridView grid)
	{
		if (grid != null && rowheadercellformat == null)
		{
			buildstringformat(ref rowheadercellformat, grid.Rows[0].HeaderCell.InheritedStyle, headercellalignment, StringAlignment.Near, headercellformatflags, StringTrimming.Word);
		}
		if (rowheadercellformat == null)
		{
			rowheadercellformat = new StringFormat(headercellformatflags);
		}
		return rowheadercellformat;
	}

	public StringFormat GetColumnHeaderCellFormat(DataGridView grid)
	{
		if (grid != null && columnheadercellformat == null)
		{
			buildstringformat(ref columnheadercellformat, grid.Columns[0].HeaderCell.InheritedStyle, headercellalignment, StringAlignment.Near, headercellformatflags, StringTrimming.Word);
		}
		if (columnheadercellformat == null)
		{
			columnheadercellformat = new StringFormat(headercellformatflags);
		}
		return columnheadercellformat;
	}

	public StringFormat GetCellFormat(DataGridView grid)
	{
		if (grid != null && cellformat == null)
		{
			buildstringformat(ref cellformat, grid.Rows[0].Cells[0].InheritedStyle, cellalignment, StringAlignment.Near, cellformatflags, StringTrimming.Word);
		}
		if (cellformat == null)
		{
			cellformat = new StringFormat(cellformatflags);
		}
		return cellformat;
	}

	private int PreviewDisplayWidth()
	{
		double num = (float)printDoc.DefaultPageSettings.Bounds.Width + 3f * printDoc.DefaultPageSettings.HardMarginY;
		return (int)(num * PrintPreviewZoom);
	}

	private int PreviewDisplayHeight()
	{
		double num = (float)printDoc.DefaultPageSettings.Bounds.Height + 3f * printDoc.DefaultPageSettings.HardMarginX;
		return (int)(num * PrintPreviewZoom);
	}

	protected virtual void OnCellOwnerDraw(DGVCellDrawingEventArgs e)
	{
		if (OwnerDraw != null)
		{
			OwnerDraw(this, e);
		}
	}

	protected DataGridViewCellStyle GetStyle(DataGridViewRow row, DataGridViewColumn col)
	{
		DataGridViewCellStyle result = row.Cells[col.Index].InheritedStyle.Clone();
		if (ColumnStyles.ContainsKey(col.Name))
		{
			result = ColumnStyles[col.Name];
		}
		if ((row.Index & 1) != 0 && AlternatingRowColumnStyles.ContainsKey(col.Name))
		{
			result = AlternatingRowColumnStyles[col.Name];
		}
		return result;
	}

	protected int GetColumnIndex(string colname)
	{
		int num = 0;
		foreach (DataGridViewColumn item in colstoprint)
		{
			if (item.Name != colname)
			{
				num++;
				continue;
			}
			break;
		}
		if (num >= colstoprint.Count)
		{
			throw new Exception("Unknown Column Name: " + colname);
		}
		return num;
	}

	public DGVPrinter()
	{
		printDoc = new PrintDocument();
		PrintMargins = new Margins(60, 60, 40, 40);
		pagenofont = new Font("Tahoma", 8f, FontStyle.Regular, GraphicsUnit.Point);
		pagenocolor = Color.Black;
		titlefont = new Font("Tahoma", 18f, FontStyle.Bold, GraphicsUnit.Point);
		titlecolor = Color.Black;
		subtitlefont = new Font("Tahoma", 12f, FontStyle.Bold, GraphicsUnit.Point);
		subtitlecolor = Color.Black;
		footerfont = new Font("Tahoma", 10f, FontStyle.Bold, GraphicsUnit.Point);
		footercolor = Color.Black;
		titlespacing = 0f;
		subtitlespacing = 0f;
		footerspacing = 0f;
		buildstringformat(ref titleformat, null, StringAlignment.Center, StringAlignment.Center, StringFormatFlags.NoWrap | StringFormatFlags.LineLimit | StringFormatFlags.NoClip, StringTrimming.Word);
		buildstringformat(ref subtitleformat, null, StringAlignment.Center, StringAlignment.Center, StringFormatFlags.NoWrap | StringFormatFlags.LineLimit | StringFormatFlags.NoClip, StringTrimming.Word);
		buildstringformat(ref footerformat, null, StringAlignment.Center, StringAlignment.Center, StringFormatFlags.NoWrap | StringFormatFlags.LineLimit | StringFormatFlags.NoClip, StringTrimming.Word);
		buildstringformat(ref pagenumberformat, null, StringAlignment.Far, StringAlignment.Center, StringFormatFlags.NoWrap | StringFormatFlags.LineLimit | StringFormatFlags.NoClip, StringTrimming.Word);
		columnheadercellformat = null;
		rowheadercellformat = null;
		cellformat = null;
		Owner = null;
		PrintPreviewZoom = 1.0;
		headercellalignment = StringAlignment.Near;
		headercellformatflags = StringFormatFlags.LineLimit | StringFormatFlags.NoClip;
		cellalignment = StringAlignment.Near;
		cellformatflags = StringFormatFlags.LineLimit | StringFormatFlags.NoClip;
	}

	public void PrintDataGridView(DataGridView dgv)
	{
		if (EnableLogging)
		{
			Logger.LogInfoMsg("PrintDataGridView process started");
		}
		if (dgv == null)
		{
			throw new Exception("Null Parameter passed to DGVPrinter.");
		}
		if (!typeof(DataGridView).IsInstanceOfType(dgv))
		{
			throw new Exception("Invalid Parameter passed to DGVPrinter.");
		}
		this.dgv = dgv;
		if (DialogResult.OK == DisplayPrintDialog())
		{
			PrintNoDisplay(dgv);
		}
	}

	public void PrintPreviewDataGridView(DataGridView dgv)
	{
		if (EnableLogging)
		{
			Logger.LogInfoMsg("PrintPreviewDataGridView process started");
		}
		if (dgv == null)
		{
			throw new Exception("Null Parameter passed to DGVPrinter.");
		}
		if (!typeof(DataGridView).IsInstanceOfType(dgv))
		{
			throw new Exception("Invalid Parameter passed to DGVPrinter.");
		}
		this.dgv = dgv;
		if (DialogResult.OK == DisplayPrintDialog())
		{
			PrintPreviewNoDisplay(dgv);
		}
	}

	public DialogResult DisplayPrintDialog()
	{
		if (EnableLogging)
		{
			Logger.LogInfoMsg("DisplayPrintDialog process started");
		}
		PrintDialog printDialog = new PrintDialog();
		printDialog.UseEXDialog = printDialogSettings.UseEXDialog;
		printDialog.AllowSelection = printDialogSettings.AllowSelection;
		printDialog.AllowSomePages = printDialogSettings.AllowSomePages;
		printDialog.AllowCurrentPage = printDialogSettings.AllowCurrentPage;
		printDialog.AllowPrintToFile = printDialogSettings.AllowPrintToFile;
		printDialog.ShowHelp = printDialogSettings.ShowHelp;
		printDialog.ShowNetwork = printDialogSettings.ShowNetwork;
		printDialog.Document = printDoc;
		if (!string.IsNullOrEmpty(printerName))
		{
			printDoc.PrinterSettings.PrinterName = printerName;
		}
		return printDialog.ShowDialog();
	}

	public void PrintNoDisplay(DataGridView dgv)
	{
		if (EnableLogging)
		{
			Logger.LogInfoMsg("PrintNoDisplay process started");
		}
		if (dgv == null)
		{
			throw new Exception("Null Parameter passed to DGVPrinter.");
		}
		if (dgv == null)
		{
			throw new Exception("Invalid Parameter passed to DGVPrinter.");
		}
		this.dgv = dgv;
		printDoc.PrintPage += PrintPageEventHandler;
		printDoc.BeginPrint += BeginPrintEventHandler;
		SetupPrint();
		printDoc.Print();
	}

	public void PrintPreviewNoDisplay(DataGridView dgv)
	{
		if (EnableLogging)
		{
			Logger.LogInfoMsg("PrintPreviewNoDisplay process started");
		}
		if (dgv == null)
		{
			throw new Exception("Null Parameter passed to DGVPrinter.");
		}
		if (dgv == null)
		{
			throw new Exception("Invalid Parameter passed to DGVPrinter.");
		}
		this.dgv = dgv;
		printDoc.PrintPage += PrintPageEventHandler;
		printDoc.BeginPrint += BeginPrintEventHandler;
		SetupPrint();
		if (PreviewDialog == null)
		{
			PreviewDialog = new PrintPreviewDialog();
		}
		PreviewDialog.Document = printDoc;
		PreviewDialog.UseAntiAlias = true;
		PreviewDialog.Owner = Owner;
		PreviewDialog.PrintPreviewControl.Zoom = PrintPreviewZoom;
		PreviewDialog.Width = PreviewDisplayWidth();
		PreviewDialog.Height = PreviewDisplayHeight();
		if (ppvIcon != null)
		{
			PreviewDialog.Icon = ppvIcon;
		}
		PreviewDialog.ShowDialog();
	}

	public bool EmbeddedPrint(DataGridView dgv, Graphics g, Rectangle area)
	{
		if (EnableLogging)
		{
			Logger.LogInfoMsg("EmbeddedPrint process started");
		}
		if (dgv == null)
		{
			throw new Exception("Null Parameter passed to DGVPrinter.");
		}
		EmbeddedPrinting = true;
		this.dgv = dgv;
		Margins printMargins = PrintMargins;
		PrintMargins.Top = area.Top;
		PrintMargins.Bottom = 0;
		PrintMargins.Left = area.Left;
		PrintMargins.Right = 0;
		pageHeight = area.Height + area.Top;
		printWidth = area.Width;
		pageWidth = area.Width + area.Left;
		PrintHeader = false;
		PrintFooter = false;
		pageno = false;
		SetupPrint();
		PrintPage(g);
		return false;
	}

	public void EmbeddedPrintMultipageSetup(DataGridView dgv, Rectangle area)
	{
		if (EnableLogging)
		{
			Logger.LogInfoMsg("EmbeddedPrintMultipageSetup process started");
		}
		if (dgv == null)
		{
			throw new Exception("Null Parameter passed to DGVPrinter.");
		}
		EmbeddedPrinting = true;
		this.dgv = dgv;
		Margins printMargins = PrintMargins;
		PrintMargins.Top = area.Top;
		PrintMargins.Bottom = 0;
		PrintMargins.Left = area.Left;
		PrintMargins.Right = 0;
		pageHeight = area.Height + area.Top;
		printWidth = area.Width;
		pageWidth = area.Width + area.Left;
		PrintHeader = false;
		PrintFooter = false;
		pageno = false;
		SetupPrint();
	}

	public void BeginPrintEventHandler(object sender, PrintEventArgs e)
	{
		if (EnableLogging)
		{
			Logger.LogInfoMsg("BeginPrintEventHandler called. Printing started.");
		}
		currentpageset = 0;
		lastrowprinted = -1;
		CurrentPage = 0;
	}

	public void PrintPageEventHandler(object sender, PrintPageEventArgs e)
	{
		if (EnableLogging)
		{
			Logger.LogInfoMsg("PrintPageEventHandler called. Printing a page.");
		}
		e.HasMorePages = PrintPage(e.Graphics);
	}

	private void SetupPrint()
	{
		if (EnableLogging)
		{
			Logger.LogInfoMsg("SetupPrint process started");
			Margins margins = printDoc.DefaultPageSettings.Margins;
			Logger.LogInfoMsg($"Initial Printer Margins are {margins.Left}, {margins.Right}, {margins.Top}, {margins.Bottom}");
		}
		if (!PrintColumnHeaders.HasValue)
		{
			PrintColumnHeaders = dgv.ColumnHeadersVisible;
		}
		if (!PrintRowHeaders.HasValue)
		{
			PrintRowHeaders = dgv.RowHeadersVisible;
		}
		if (RowHeaderCellStyle == null && dgv.Rows.Count != 0)
		{
			RowHeaderCellStyle = dgv.Rows[0].HeaderCell.InheritedStyle;
		}
		if (columnheadercellformat == null)
		{
			buildstringformat(ref columnheadercellformat, dgv.Columns[0].HeaderCell.InheritedStyle, headercellalignment, StringAlignment.Near, headercellformatflags, StringTrimming.Word);
		}
		if (rowheadercellformat == null)
		{
			buildstringformat(ref rowheadercellformat, RowHeaderCellStyle, headercellalignment, StringAlignment.Near, headercellformatflags, StringTrimming.Word);
		}
		if (cellformat == null)
		{
			buildstringformat(ref cellformat, dgv.DefaultCellStyle, cellalignment, StringAlignment.Near, cellformatflags, StringTrimming.Word);
		}
		if (!EmbeddedPrinting)
		{
			int num = (int)Math.Round(printDoc.DefaultPageSettings.HardMarginX);
			int num2 = (int)Math.Round(printDoc.DefaultPageSettings.HardMarginY);
			int num3 = ((!printDoc.DefaultPageSettings.Landscape) ? ((int)Math.Round(printDoc.DefaultPageSettings.PrintableArea.Width)) : ((int)Math.Round(printDoc.DefaultPageSettings.PrintableArea.Height)));
			pageHeight = printDoc.DefaultPageSettings.Bounds.Height;
			pageWidth = printDoc.DefaultPageSettings.Bounds.Width;
			PrintMargins = printDoc.DefaultPageSettings.Margins;
			PrintMargins.Right = ((num > PrintMargins.Right) ? num : PrintMargins.Right);
			PrintMargins.Left = ((num > PrintMargins.Left) ? num : PrintMargins.Left);
			PrintMargins.Top = ((num2 > PrintMargins.Top) ? num2 : PrintMargins.Top);
			PrintMargins.Bottom = ((num2 > PrintMargins.Bottom) ? num2 : PrintMargins.Bottom);
			printWidth = pageWidth - PrintMargins.Left - PrintMargins.Right;
			printWidth = ((printWidth > num3) ? num3 : printWidth);
			if (EnableLogging)
			{
				Logger.LogInfoMsg($"Printer 'Hard' X limit is {num} and 'Hard' Y limit is {num2}");
				Logger.LogInfoMsg($"Printer height limit is {pageHeight} and width limit is {pageWidth}, print width is {printWidth}");
				Logger.LogInfoMsg($"Final overall margins are {PrintMargins.Left}, {PrintMargins.Right}, {PrintMargins.Top}, {PrintMargins.Bottom}");
				Logger.LogInfoMsg($"Table Alignment is {TableAlignment.ToString()}");
			}
		}
		printRange = printDoc.PrinterSettings.PrintRange;
		if (EnableLogging)
		{
			Logger.LogInfoMsg($"PrintRange is {printRange}");
		}
		if (PrintRange.SomePages == printRange)
		{
			fromPage = printDoc.PrinterSettings.FromPage;
			toPage = printDoc.PrinterSettings.ToPage;
		}
		else
		{
			fromPage = 0;
			toPage = int.MaxValue;
		}
		SetupPrintRange();
		SetupColumns();
		measureprintarea(printDoc.PrinterSettings.CreateMeasurementGraphics());
		totalpages = Pagination();
	}

	private void SetupColumns()
	{
		foreach (string fixedcolumnname in fixedcolumnnames)
		{
			try
			{
				fixedcolumns.Add(GetColumnIndex(fixedcolumnname));
			}
			catch
			{
				colstoprint.Add(dgv.Columns[fixedcolumnname]);
				fixedcolumns.Add(GetColumnIndex(fixedcolumnname));
			}
		}
		foreach (DataGridViewColumn item in colstoprint)
		{
			if (publicwidthoverrides.ContainsKey(item.Name))
			{
				colwidthsoverride.Add(publicwidthoverrides[item.Name]);
			}
			else
			{
				colwidthsoverride.Add(-1f);
			}
		}
	}

	private void SetupPrintRange()
	{
		SortedList sortedList = null;
		SortedList sortedList2 = null;
		if (PrintRange.Selection == printRange)
		{
			sortedList = new SortedList(dgv.SelectedCells.Count);
			sortedList2 = new SortedList(dgv.SelectedCells.Count);
			if (dgv.SelectedRows.Count != 0)
			{
				sortedList = new SortedList(dgv.SelectedRows.Count);
				sortedList2 = new SortedList(dgv.Columns.Count);
				sortedList = new SortedList(dgv.SelectedRows.Count);
				foreach (DataGridViewRow selectedRow in dgv.SelectedRows)
				{
					if (selectedRow.Visible && !selectedRow.IsNewRow)
					{
						sortedList.Add(selectedRow.Index, selectedRow);
					}
				}
				foreach (DataGridViewColumn column in dgv.Columns)
				{
					if (column.Visible)
					{
						sortedList2.Add(column.DisplayIndex, column);
					}
				}
			}
			else if (dgv.SelectedColumns.Count != 0)
			{
				sortedList = new SortedList(dgv.Rows.Count);
				sortedList2 = new SortedList(dgv.SelectedColumns.Count);
				foreach (DataGridViewRow item in (IEnumerable)dgv.Rows)
				{
					if (item.Visible && !item.IsNewRow)
					{
						sortedList.Add(item.Index, item);
					}
				}
				foreach (DataGridViewColumn selectedColumn in dgv.SelectedColumns)
				{
					if (selectedColumn.Visible)
					{
						sortedList2.Add(selectedColumn.DisplayIndex, selectedColumn);
					}
				}
			}
			else
			{
				sortedList = new SortedList(dgv.SelectedCells.Count);
				sortedList2 = new SortedList(dgv.SelectedCells.Count);
				foreach (DataGridViewCell selectedCell in dgv.SelectedCells)
				{
					int displayIndex = selectedCell.OwningColumn.DisplayIndex;
					int columnIndex = selectedCell.ColumnIndex;
					int rowIndex = selectedCell.RowIndex;
					if (!sortedList.Contains(rowIndex))
					{
						DataGridViewRow dataGridViewRow3 = dgv.Rows[rowIndex];
						if (dataGridViewRow3.Visible && !dataGridViewRow3.IsNewRow)
						{
							sortedList.Add(rowIndex, dgv.Rows[rowIndex]);
						}
					}
					if (!sortedList2.Contains(displayIndex))
					{
						sortedList2.Add(displayIndex, dgv.Columns[columnIndex]);
					}
				}
			}
		}
		else if (PrintRange.CurrentPage == printRange)
		{
			sortedList = new SortedList(dgv.DisplayedRowCount(includePartialRow: true));
			sortedList2 = new SortedList(dgv.Columns.Count);
			for (int i = dgv.FirstDisplayedScrollingRowIndex; i < dgv.FirstDisplayedScrollingRowIndex + dgv.DisplayedRowCount(includePartialRow: true); i++)
			{
				DataGridViewRow dataGridViewRow4 = dgv.Rows[i];
				if (dataGridViewRow4.Visible)
				{
					sortedList.Add(dataGridViewRow4.Index, dataGridViewRow4);
				}
			}
			foreach (DataGridViewColumn column2 in dgv.Columns)
			{
				if (column2.Visible)
				{
					sortedList2.Add(column2.DisplayIndex, column2);
				}
			}
		}
		else
		{
			sortedList = new SortedList(dgv.Rows.Count);
			sortedList2 = new SortedList(dgv.Columns.Count);
			foreach (DataGridViewRow item2 in (IEnumerable)dgv.Rows)
			{
				if (item2.Visible && !item2.IsNewRow)
				{
					sortedList.Add(item2.Index, item2);
				}
			}
			foreach (DataGridViewColumn column3 in dgv.Columns)
			{
				if (column3.Visible)
				{
					sortedList2.Add(column3.DisplayIndex, column3);
				}
			}
		}
		rowstoprint = new List<rowdata>(sortedList.Count);
		foreach (object value in sortedList.Values)
		{
			rowstoprint.Add(new rowdata
			{
				row = (DataGridViewRow)value
			});
		}
		colstoprint = new List<DataGridViewColumn>(sortedList2.Count);
		foreach (object value2 in sortedList2.Values)
		{
			colstoprint.Add(value2);
		}
		foreach (string hideColumn in HideColumns)
		{
			colstoprint.Remove(dgv.Columns[hideColumn]);
		}
		if (EnableLogging)
		{
			Logger.LogInfoMsg($"Grid Printout Range is {colstoprint.Count} columns");
		}
		if (EnableLogging)
		{
			Logger.LogInfoMsg($"Grid Printout Range is {rowstoprint.Count} rows");
		}
	}

	private void buildstringformat(ref StringFormat format, DataGridViewCellStyle controlstyle, StringAlignment alignment, StringAlignment linealignment, StringFormatFlags flags, StringTrimming trim)
	{
		if (format == null)
		{
			format = new StringFormat();
		}
		format.Alignment = alignment;
		format.LineAlignment = linealignment;
		format.FormatFlags = flags;
		format.Trimming = trim;
		if (dgv != null && RightToLeft.Yes == dgv.RightToLeft)
		{
			format.FormatFlags |= StringFormatFlags.DirectionRightToLeft;
		}
		if (controlstyle != null)
		{
			DataGridViewContentAlignment alignment2 = controlstyle.Alignment;
			if (alignment2.ToString().Contains("Center"))
			{
				format.Alignment = StringAlignment.Center;
			}
			else if (alignment2.ToString().Contains("Left"))
			{
				format.Alignment = StringAlignment.Near;
			}
			else if (alignment2.ToString().Contains("Right"))
			{
				format.Alignment = StringAlignment.Far;
			}
			if (alignment2.ToString().Contains("Top"))
			{
				format.LineAlignment = StringAlignment.Near;
			}
			else if (alignment2.ToString().Contains("Middle"))
			{
				format.LineAlignment = StringAlignment.Center;
			}
			else if (alignment2.ToString().Contains("Bottom"))
			{
				format.LineAlignment = StringAlignment.Far;
			}
		}
	}

	private SizeF calccellsize(Graphics g, DataGridViewCell cell, DataGridViewCellStyle cellstyle, float basewidth, float overridewidth, StringFormat format)
	{
		SizeF result = new SizeF(cell.Size);
		if (RowHeight == RowHeightSetting.DataHeight || ColumnWidth == ColumnWidthSetting.DataWidth || ColumnWidthSetting.Porportional == ColumnWidth)
		{
			SizeF sizeF;
			if ("DataGridViewImageCell" == dgv.Columns[cell.ColumnIndex].CellType.Name && ("Image" == cell.ValueType.Name || "Byte[]" == cell.ValueType.Name))
			{
				if (cell.Value == null || typeof(DBNull) == cell.Value.GetType())
				{
					return new SizeF(1f, 1f);
				}
				Image image;
				if ("Image" == cell.ValueType.Name || "Object" == cell.ValueType.Name)
				{
					image = (Image)cell.Value;
				}
				else
				{
					if (!("Byte[]" == cell.ValueType.Name))
					{
						throw new Exception($"Unknown image cell underlying type: {cell.ValueType.Name} in column {cell.ColumnIndex}");
					}
					ImageConverter imageConverter = new ImageConverter();
					image = (Image)imageConverter.ConvertFrom((byte[])cell.Value);
				}
				sizeF = image.Size;
			}
			else
			{
				float width = ((-1f != overridewidth) ? overridewidth : basewidth);
				sizeF = g.MeasureString(cell.EditedFormattedValue.ToString(), cellstyle.Font, new SizeF(width, 2.1474836E+09f), format);
				if ((float)printWidth < sizeF.Width)
				{
					sizeF = g.MeasureString(cell.FormattedValue.ToString(), cellstyle.Font, new SizeF(pageWidth - cellstyle.Padding.Left - cellstyle.Padding.Right, 2.1474836E+09f), format);
				}
			}
			if (RowHeight == RowHeightSetting.DataHeight)
			{
				result.Height = sizeF.Height + (float)cellstyle.Padding.Top + (float)cellstyle.Padding.Bottom;
			}
			if (ColumnWidth == ColumnWidthSetting.DataWidth || ColumnWidthSetting.Porportional == ColumnWidth)
			{
				result.Width = sizeF.Width + (float)cellstyle.Padding.Left + (float)cellstyle.Padding.Right;
			}
		}
		return result;
	}

	private void RecalcRowHeights(Graphics g, int colindex, float newcolwidth)
	{
		DataGridViewCell dataGridViewCell = null;
		float num = 0f;
		for (int i = 0; i < rowstoprint.Count; i++)
		{
			dataGridViewCell = rowstoprint[i].row.Cells[((DataGridViewColumn)colstoprint[colindex]).Index];
			if (RowHeight == RowHeightSetting.DataHeight)
			{
				StringFormat format = null;
				DataGridViewCellStyle style = GetStyle(rowstoprint[i].row, (DataGridViewColumn)colstoprint[colindex]);
				buildstringformat(ref format, style, cellformat.Alignment, cellformat.LineAlignment, cellformat.FormatFlags, cellformat.Trimming);
				num = calccellsize(g, dataGridViewCell, style, newcolwidth, colwidthsoverride[colindex], format).Height;
			}
			else
			{
				num = dataGridViewCell.Size.Height;
			}
			rowstoprint[i].height = ((rowstoprint[i].height < num) ? num : rowstoprint[i].height);
		}
	}

	private void measureprintarea(Graphics g)
	{
		colwidths = new List<float>(colstoprint.Count);
		footerHeight = 0f;
		for (int i = 0; i < colstoprint.Count; i++)
		{
			DataGridViewColumn dataGridViewColumn = (DataGridViewColumn)colstoprint[i];
			StringFormat format = null;
			DataGridViewCellStyle dataGridViewCellStyle = dataGridViewColumn.HeaderCell.InheritedStyle.Clone();
			if (ColumnHeaderStyles.ContainsKey(dataGridViewColumn.Name))
			{
				dataGridViewCellStyle = columnheaderstyles[dataGridViewColumn.Name];
				buildstringformat(ref format, dataGridViewCellStyle, cellformat.Alignment, cellformat.LineAlignment, cellformat.FormatFlags, cellformat.Trimming);
			}
			else if (dataGridViewColumn.HasDefaultCellStyle)
			{
				buildstringformat(ref format, dataGridViewCellStyle, cellformat.Alignment, cellformat.LineAlignment, cellformat.FormatFlags, cellformat.Trimming);
			}
			else
			{
				format = columnheadercellformat;
			}
			SizeF sizeF = dataGridViewColumn.HeaderCell.Size;
			float num = 0f;
			if (0f <= colwidthsoverride[i])
			{
				colwidths.Add(colwidthsoverride[i]);
			}
			else if (ColumnWidthSetting.CellWidth == ColumnWidth || ColumnWidthSetting.Porportional == ColumnWidth)
			{
				num = dataGridViewColumn.HeaderCell.Size.Width;
				sizeF = calccellsize(g, dataGridViewColumn.HeaderCell, dataGridViewCellStyle, num, colwidthsoverride[i], columnheadercellformat);
				colwidths.Add(dataGridViewColumn.Width);
			}
			else
			{
				num = printWidth;
				sizeF = calccellsize(g, dataGridViewColumn.HeaderCell, dataGridViewCellStyle, num, colwidthsoverride[i], columnheadercellformat);
				colwidths.Add(sizeF.Width);
			}
			if (RowHeight == RowHeightSetting.DataHeight)
			{
				colheaderheight = ((colheaderheight < sizeF.Height) ? sizeF.Height : colheaderheight);
			}
			else
			{
				colheaderheight = dataGridViewColumn.HeaderCell.Size.Height;
			}
		}
		if (pageno)
		{
			pagenumberHeight = g.MeasureString("Page", pagenofont, printWidth, pagenumberformat).Height;
		}
		if (PrintHeader)
		{
			titleheight = g.MeasureString(title, titlefont, printWidth, titleformat).Height;
			subtitleheight = g.MeasureString(subtitle, subtitlefont, printWidth, subtitleformat).Height;
		}
		if (PrintFooter)
		{
			if (!string.IsNullOrEmpty(footer))
			{
				footerHeight += g.MeasureString(footer, footerfont, printWidth, footerformat).Height;
			}
			footerHeight += footerspacing;
		}
		for (int i = 0; i < rowstoprint.Count; i++)
		{
			DataGridViewRow row = rowstoprint[i].row;
			if (PrintRowHeaders.Value)
			{
				string text = (string.IsNullOrEmpty(row.HeaderCell.FormattedValue.ToString()) ? rowheadercelldefaulttext : row.HeaderCell.FormattedValue.ToString());
				SizeF sizeF2 = g.MeasureString(text, row.HeaderCell.InheritedStyle.Font);
				rowheaderwidth = ((rowheaderwidth < sizeF2.Width) ? sizeF2.Width : rowheaderwidth);
			}
			for (int j = 0; j < colstoprint.Count; j++)
			{
				DataGridViewColumn dataGridViewColumn = (DataGridViewColumn)colstoprint[j];
				StringFormat format2 = null;
				DataGridViewCellStyle style = GetStyle(row, dataGridViewColumn);
				buildstringformat(ref format2, style, cellformat.Alignment, cellformat.LineAlignment, cellformat.FormatFlags, cellformat.Trimming);
				float num2;
				if (0f <= colwidthsoverride[j])
				{
					num2 = colwidthsoverride[j];
				}
				else if (ColumnWidthSetting.CellWidth == ColumnWidth || ColumnWidthSetting.Porportional == ColumnWidth)
				{
					num2 = colwidths[j];
				}
				else
				{
					num2 = printWidth;
					num2 -= (float)(style.Padding.Left + style.Padding.Right);
					num2 = calccellsize(g, row.Cells[dataGridViewColumn.Index], style, num2, colwidthsoverride[j], format2).Width;
				}
				if (!(0f <= colwidthsoverride[j]) && ColumnWidth == ColumnWidthSetting.DataWidth)
				{
					colwidths[j] = ((colwidths[j] < num2) ? num2 : colwidths[j]);
				}
			}
		}
		pagesets = new List<PageDef>();
		pagesets.Add(new PageDef(PrintMargins, colstoprint.Count, pageWidth));
		int num3 = 0;
		pagesets[num3].coltotalwidth = rowheaderwidth;
		for (int j = 0; j < fixedcolumns.Count; j++)
		{
			int num4 = fixedcolumns[j];
			pagesets[num3].columnindex.Add(num4);
			pagesets[num3].colstoprint.Add(colstoprint[num4]);
			pagesets[num3].colwidths.Add(colwidths[num4]);
			pagesets[num3].colwidthsoverride.Add(colwidthsoverride[num4]);
			pagesets[num3].coltotalwidth += ((colwidthsoverride[num4] >= 0f) ? colwidthsoverride[num4] : colwidths[num4]);
		}
		if ((float)printWidth < pagesets[num3].coltotalwidth)
		{
			throw new Exception("Fixed column widths exceed the page width.");
		}
		for (int i = 0; i < colstoprint.Count; i++)
		{
			if (fixedcolumns.Contains(i))
			{
				continue;
			}
			float num5 = ((colwidthsoverride[i] >= 0f) ? colwidthsoverride[i] : colwidths[i]);
			if ((float)printWidth < pagesets[num3].coltotalwidth + num5 && i != 0)
			{
				pagesets.Add(new PageDef(PrintMargins, colstoprint.Count, pageWidth));
				num3++;
				pagesets[num3].coltotalwidth = rowheaderwidth;
				for (int j = 0; j < fixedcolumns.Count; j++)
				{
					int num6 = fixedcolumns[j];
					pagesets[num3].columnindex.Add(num6);
					pagesets[num3].colstoprint.Add(colstoprint[num6]);
					pagesets[num3].colwidths.Add(colwidths[num6]);
					pagesets[num3].colwidthsoverride.Add(colwidthsoverride[num6]);
					pagesets[num3].coltotalwidth += ((colwidthsoverride[num6] >= 0f) ? colwidthsoverride[num6] : colwidths[num6]);
				}
				if ((float)printWidth < pagesets[num3].coltotalwidth)
				{
					throw new Exception("Fixed column widths exceed the page width.");
				}
			}
			pagesets[num3].columnindex.Add(i);
			pagesets[num3].colstoprint.Add(colstoprint[i]);
			pagesets[num3].colwidths.Add(colwidths[i]);
			pagesets[num3].colwidthsoverride.Add(colwidthsoverride[i]);
			pagesets[num3].coltotalwidth += num5;
		}
		if (RightToLeft.Yes == dgv.RightToLeft)
		{
			for (num3 = 0; num3 < pagesets.Count; num3++)
			{
				pagesets[num3].columnindex.Reverse();
				pagesets[num3].colstoprint.Reverse();
				pagesets[num3].colwidths.Reverse();
				pagesets[num3].colwidthsoverride.Reverse();
			}
		}
		for (int i = 0; i < pagesets.Count; i++)
		{
			PageDef pageDef = pagesets[i];
			if (EnableLogging)
			{
				string text2 = "";
				Logger.LogInfoMsg($"PageSet {i} Information ----------------------------------------------");
				for (int k = 0; k < pageDef.colstoprint.Count; k++)
				{
					text2 = $"{text2},{((DataGridViewColumn)pageDef.colstoprint[k]).Index}";
				}
				Logger.LogInfoMsg($"Measured columns {text2.Substring(1)}");
				text2 = "";
				for (int l = 0; l < pageDef.colstoprint.Count; l++)
				{
					text2 = $"{text2},{pageDef.colwidths[l]}";
				}
				Logger.LogInfoMsg($"Original Column Widths: {text2.Substring(1)}");
				text2 = "";
				for (int m = 0; m < pageDef.colstoprint.Count; m++)
				{
					text2 = $"{text2},{pageDef.colwidthsoverride[m]}";
				}
				Logger.LogInfoMsg($"Overridden Column Widths: {text2.Substring(1)}");
				text2 = "";
			}
			AdjustPageSets(g, pageDef);
			if (EnableLogging)
			{
				string text3 = "";
				for (int n = 0; n < pageDef.colstoprint.Count; n++)
				{
					text3 = $"{text3},{pageDef.colwidths[n]}";
				}
				Logger.LogInfoMsg($"Final Column Widths: {text3.Substring(1)}");
				text3 = "";
				Logger.LogInfoMsg($"pageset print width is {pageDef.printWidth}, total column width to be printed is {pageDef.coltotalwidth}");
			}
		}
	}

	private void AdjustPageSets(Graphics g, PageDef pageset)
	{
		float num = rowheaderwidth;
		float num2 = 0f;
		for (int i = 0; i < pageset.colwidthsoverride.Count; i++)
		{
			if (pageset.colwidthsoverride[i] >= 0f)
			{
				num += pageset.colwidthsoverride[i];
			}
		}
		for (int i = 0; i < pageset.colwidths.Count; i++)
		{
			if (pageset.colwidthsoverride[i] < 0f)
			{
				num2 += pageset.colwidths[i];
			}
		}
		float num3 = (((!porportionalcolumns && ColumnWidthSetting.Porportional != ColumnWidth) || !(0f < num2)) ? 1f : (((float)printWidth - num) / num2));
		pageset.coltotalwidth = rowheaderwidth;
		for (int i = 0; i < pageset.colwidths.Count; i++)
		{
			if (pageset.colwidthsoverride[i] >= 0f)
			{
				pageset.colwidths[i] = pageset.colwidthsoverride[i];
			}
			else if (ColumnWidthSetting.Porportional == ColumnWidth)
			{
				pageset.colwidths[i] = pageset.colwidths[i] * num3;
			}
			else if (pageset.colwidths[i] > (float)printWidth - pageset.coltotalwidth)
			{
				pageset.colwidths[i] = (float)printWidth - pageset.coltotalwidth;
			}
			RecalcRowHeights(g, pageset.columnindex[i], pageset.colwidths[i]);
			pageset.coltotalwidth += pageset.colwidths[i];
		}
		if (Alignment.Left == tablealignment)
		{
			pageset.margins.Right = pageWidth - pageset.margins.Left - (int)pageset.coltotalwidth;
			if (0 > pageset.margins.Right)
			{
				pageset.margins.Right = 0;
			}
		}
		else if (Alignment.Right == tablealignment)
		{
			pageset.margins.Left = pageWidth - pageset.margins.Right - (int)pageset.coltotalwidth;
			if (0 > pageset.margins.Left)
			{
				pageset.margins.Left = 0;
			}
		}
		else if (Alignment.Center == tablealignment)
		{
			pageset.margins.Left = (pageWidth - (int)pageset.coltotalwidth) / 2;
			if (0 > pageset.margins.Left)
			{
				pageset.margins.Left = 0;
			}
			pageset.margins.Right = pageset.margins.Left;
		}
	}

	private int Pagination()
	{
		float num = 0f;
		paging paging2 = paging.keepgoing;
		CurrentPage = 1;
		staticheight = (float)pageHeight - FooterHeight - (float)pagesets[currentpageset].margins.Bottom;
		staticheight -= PageNumberHeight;
		num = (float)PrintMargins.Top + HeaderHeight;
		if (!string.IsNullOrEmpty(breakonvaluechange))
		{
			oldvalue = rowstoprint[0].row.Cells[breakonvaluechange].EditedFormattedValue;
		}
		for (int i = 0; i < rowstoprint.Count; i++)
		{
			if (num + rowstoprint[i].height >= staticheight)
			{
				paging2 = paging.outofroom;
			}
			if (!string.IsNullOrEmpty(breakonvaluechange) && !oldvalue.Equals(rowstoprint[i].row.Cells[breakonvaluechange].EditedFormattedValue))
			{
				paging2 = paging.datachange;
				oldvalue = rowstoprint[i].row.Cells[breakonvaluechange].EditedFormattedValue;
			}
			if (paging2 != paging.keepgoing)
			{
				rowstoprint[i].pagebreak = true;
				CurrentPage++;
				if (CurrentPage > toPage)
				{
					return toPage;
				}
				if (KeepRowsTogether || paging2 == paging.datachange || (paging2 == paging.outofroom && staticheight - num < KeepRowsTogetherTolerance))
				{
					num = rowstoprint[i].height;
				}
				else
				{
					rowstoprint[i].splitrow = true;
					num = num + rowstoprint[i].height - staticheight;
				}
				staticheight = (float)pageHeight - FooterHeight - (float)pagesets[currentpageset].margins.Bottom;
				staticheight += PageNumberHeight;
				num += (float)PrintMargins.Top + HeaderHeight + PageNumberHeight;
			}
			else
			{
				num += rowstoprint[i].height;
			}
			paging2 = paging.keepgoing;
		}
		return CurrentPage;
	}

	private bool DetermineHasMorePages()
	{
		currentpageset++;
		if (currentpageset < pagesets.Count)
		{
			return true;
		}
		return false;
	}

	private bool PrintPage(Graphics g)
	{
		int num = 0;
		bool flag = false;
		bool flag2 = false;
		float num2 = pagesets[currentpageset].margins.Top;
		CurrentPage++;
		if (EnableLogging)
		{
			Logger.LogInfoMsg($"Print Page processing page {CurrentPage} -----------------------");
		}
		if (CurrentPage >= fromPage && CurrentPage <= toPage)
		{
			flag2 = true;
		}
		staticheight = (float)pageHeight - FooterHeight - (float)pagesets[currentpageset].margins.Bottom;
		if (!pagenumberontop)
		{
			staticheight -= PageNumberHeight;
		}
		float num3 = 0f;
		rowdata rowdata2 = null;
		rowdata rowdata3 = null;
		while (!flag2)
		{
			if (EnableLogging)
			{
				Logger.LogInfoMsg($"Print Page skipping page {CurrentPage} part {currentpageset + 1}");
			}
			num2 = (float)pagesets[currentpageset].margins.Top + HeaderHeight + PageNumberHeight;
			bool flag3 = false;
			currentrow = lastrowprinted + 1;
			num = currentrow;
			do
			{
				rowdata2 = rowstoprint[currentrow];
				num3 = ((rowdata2.height - rowstartlocation > staticheight - num2) ? (staticheight - num2) : (rowdata2.height - rowstartlocation));
				num2 += num3;
				lastrowprinted++;
				currentrow++;
				rowdata3 = ((currentrow < rowstoprint.Count) ? rowstoprint[currentrow] : null);
				if (rowdata3 != null && rowdata3.pagebreak)
				{
					flag3 = true;
					if (rowdata3.splitrow)
					{
						rowstartlocation += ((rowdata3.height - rowstartlocation > staticheight - num2) ? (staticheight - num2) : (rowdata3.height - rowstartlocation));
					}
				}
				else
				{
					rowstartlocation = 0f;
				}
				if (0f == rowstartlocation && lastrowprinted >= rowstoprint.Count - 1)
				{
					flag3 = true;
				}
			}
			while (!flag3);
			if (EnableLogging)
			{
				Logger.LogInfoMsg($"Print Page skipped rows {num} to {currentrow}");
			}
			CurrentPage++;
			if (CurrentPage >= fromPage && CurrentPage <= toPage)
			{
				flag2 = true;
			}
			if (0f != rowstartlocation)
			{
				flag = true;
			}
			else if (lastrowprinted >= rowstoprint.Count - 1 || CurrentPage > toPage)
			{
				flag = DetermineHasMorePages();
				lastrowprinted = -1;
				CurrentPage = 0;
				return flag;
			}
		}
		if (EnableLogging)
		{
			Logger.LogInfoMsg($"Print Page printing page {CurrentPage} part {currentpageset + 1}");
			Margins margins = pagesets[currentpageset].margins;
			Logger.LogInfoMsg($"Current Margins are {margins.Left}, {margins.Right}, {margins.Top}, {margins.Bottom}");
		}
		ImbeddedImageList.Where((ImbeddedImage p) => p.ImageLocation == Location.Absolute).DrawImbeddedImage(g, pagesets[currentpageset].printWidth, pageHeight, pagesets[currentpageset].margins);
		num2 = pagesets[currentpageset].margins.Top;
		if (PrintHeader)
		{
			ImbeddedImageList.Where((ImbeddedImage p) => p.ImageLocation == Location.Header).DrawImbeddedImage(g, pagesets[currentpageset].printWidth, pageHeight, pagesets[currentpageset].margins);
			if (pagenumberontop)
			{
				num2 = PrintPageNo(g, num2);
			}
			if (0f != TitleHeight && !string.IsNullOrEmpty(title))
			{
				printsection(g, ref num2, title, titlefont, titlecolor, titleformat, overridetitleformat, pagesets[currentpageset], titlebackground, titleborder);
			}
			num2 += TitleHeight;
			if (0f != SubTitleHeight && !string.IsNullOrEmpty(subtitle))
			{
				printsection(g, ref num2, subtitle, subtitlefont, subtitlecolor, subtitleformat, overridesubtitleformat, pagesets[currentpageset], subtitlebackground, subtitleborder);
			}
			num2 += SubTitleHeight;
		}
		if (PrintColumnHeaders.Value)
		{
			printcolumnheaders(g, ref num2, pagesets[currentpageset]);
		}
		bool flag4 = true;
		currentrow = lastrowprinted + 1;
		num = currentrow;
		if (currentrow >= rowstoprint.Count)
		{
			flag4 = false;
		}
		while (flag4)
		{
			rowdata2 = rowstoprint[currentrow];
			num3 = printrow(g, num2, rowdata2.row, pagesets[currentpageset], rowstartlocation);
			num2 += num3;
			lastrowprinted++;
			currentrow++;
			rowdata3 = ((currentrow < rowstoprint.Count) ? rowstoprint[currentrow] : null);
			if (rowdata3 != null && rowdata3.pagebreak)
			{
				flag4 = false;
				if (rowdata3.splitrow)
				{
					rowstartlocation += printrow(g, num2, rowdata3.row, pagesets[currentpageset], rowstartlocation);
				}
			}
			else
			{
				rowstartlocation = 0f;
			}
			if (0f == rowstartlocation && lastrowprinted >= rowstoprint.Count - 1)
			{
				flag4 = false;
			}
		}
		if (EnableLogging)
		{
			Logger.LogInfoMsg($"Print Page printed rows {num} to {currentrow}");
			PageDef pageDef = pagesets[currentpageset];
			string text = "";
			for (int num4 = 0; num4 < pageDef.colstoprint.Count; num4++)
			{
				text = $"{text},{((DataGridViewColumn)pageDef.colstoprint[num4]).Index}";
			}
			Logger.LogInfoMsg($"Print Page printed columns {text.Substring(1)}");
		}
		if (PrintFooter)
		{
			ImbeddedImageList.Where((ImbeddedImage p) => p.ImageLocation == Location.Footer).DrawImbeddedImage(g, pagesets[currentpageset].printWidth, pageHeight, pagesets[currentpageset].margins);
			num2 = (float)pageHeight - footerHeight - (float)pagesets[currentpageset].margins.Bottom;
			num2 += footerspacing;
			if (!pagenumberontop)
			{
				num2 = PrintPageNo(g, num2);
			}
			if (0f != FooterHeight)
			{
				printfooter(g, ref num2, pagesets[currentpageset]);
			}
		}
		if (0f != rowstartlocation)
		{
			flag = true;
		}
		if (CurrentPage >= toPage || lastrowprinted >= rowstoprint.Count - 1)
		{
			flag = DetermineHasMorePages();
			rowstartlocation = 0f;
			lastrowprinted = -1;
			CurrentPage = 0;
		}
		else
		{
			flag = true;
		}
		return flag;
	}

	private float PrintPageNo(Graphics g, float printpos)
	{
		if (pageno)
		{
			string text = pagetext + CurrentPage.ToString(CultureInfo.CurrentCulture);
			if (showtotalpagenumber)
			{
				text = text + pageseparator + totalpages.ToString(CultureInfo.CurrentCulture);
			}
			if (1 < pagesets.Count)
			{
				text = text + parttext + (currentpageset + 1).ToString(CultureInfo.CurrentCulture);
			}
			printsection(g, ref printpos, text, pagenofont, pagenocolor, pagenumberformat, overridepagenumberformat, pagesets[currentpageset], null, null);
			if (pagenumberonseparateline)
			{
				printpos += pagenumberHeight;
			}
		}
		return printpos;
	}

	private void printsection(Graphics g, ref float pos, string text, Font font, Color color, StringFormat format, bool useroverride, PageDef pageset, Brush background, Pen border)
	{
		SizeF sizeF = g.MeasureString(text, font, pageset.printWidth, format);
		RectangleF rectangleF = new RectangleF(pageset.margins.Left, pos, pageset.printWidth, sizeF.Height);
		if (background != null)
		{
			g.FillRectangle(background, rectangleF);
		}
		if (border != null)
		{
			g.DrawRectangle(border, rectangleF.X, rectangleF.Y, rectangleF.Width, rectangleF.Height);
		}
		g.DrawString(text, font, new SolidBrush(color), rectangleF, format);
	}

	private void printfooter(Graphics g, ref float pos, PageDef pageset)
	{
		printsection(g, ref pos, footer, footerfont, footercolor, footerformat, overridefooterformat, pageset, footerbackground, footerborder);
	}

	private void printcolumnheaders(Graphics g, ref float pos, PageDef pageset)
	{
		float num = (float)pageset.margins.Left + rowheaderwidth;
		Pen pen = new Pen(dgv.GridColor, 1f);
		for (int i = 0; i < pageset.colstoprint.Count; i++)
		{
			DataGridViewColumn dataGridViewColumn = (DataGridViewColumn)pageset.colstoprint[i];
			float width = ((pageset.colwidths[i] > (float)pageset.printWidth - rowheaderwidth) ? ((float)pageset.printWidth - rowheaderwidth) : pageset.colwidths[i]);
			DataGridViewCellStyle style = dataGridViewColumn.HeaderCell.InheritedStyle.Clone();
			if (ColumnHeaderStyles.ContainsKey(dataGridViewColumn.Name))
			{
				style = ColumnHeaderStyles[dataGridViewColumn.Name];
			}
			RectangleF cellprintarea = new RectangleF(num, pos, width, colheaderheight);
			DrawCell(g, cellprintarea, style, dataGridViewColumn.HeaderCell, 0f, columnheadercellformat, pen);
			num += pageset.colwidths[i];
		}
		pos += colheaderheight + ((dgv.ColumnHeadersBorderStyle != DataGridViewHeaderBorderStyle.None) ? pen.Width : 0f);
	}

	private float printrow(Graphics g, float finalpos, DataGridViewRow row, PageDef pageset, float startlocation)
	{
		float num = pageset.margins.Left;
		Pen lines = new Pen(dgv.GridColor, 1f);
		float width = ((pageset.coltotalwidth > (float)pageset.printWidth) ? ((float)pageset.printWidth) : pageset.coltotalwidth);
		float num2 = ((rowstoprint[currentrow].height - startlocation > staticheight - finalpos) ? (staticheight - finalpos) : (rowstoprint[currentrow].height - startlocation));
		DataGridViewCellStyle dataGridViewCellStyle = row.InheritedStyle.Clone();
		DataGridViewCellStyle style = row.HeaderCell.InheritedStyle.Clone();
		g.FillRectangle(rect: new RectangleF(num, finalpos, width, num2), brush: new SolidBrush(dataGridViewCellStyle.BackColor));
		if (PrintRowHeaders.Value)
		{
			RectangleF cellprintarea = new RectangleF(num, finalpos, rowheaderwidth, num2);
			DrawCell(g, cellprintarea, style, row.HeaderCell, startlocation, rowheadercellformat, lines);
			num += rowheaderwidth;
		}
		for (int i = 0; i < pageset.colstoprint.Count; i++)
		{
			DataGridViewColumn dataGridViewColumn = (DataGridViewColumn)pageset.colstoprint[i];
			DataGridViewCell cell = row.Cells[dataGridViewColumn.Index];
			float num3 = ((pageset.colwidths[i] > (float)pageset.printWidth - rowheaderwidth) ? ((float)pageset.printWidth - rowheaderwidth) : pageset.colwidths[i]);
			if (num3 > 0f)
			{
				StringFormat format = null;
				Font font = null;
				DataGridViewCellStyle style2 = GetStyle(row, dataGridViewColumn);
				buildstringformat(ref format, style2, cellformat.Alignment, cellformat.LineAlignment, cellformat.FormatFlags, cellformat.Trimming);
				font = style2.Font;
				RectangleF cellprintarea2 = new RectangleF(num, finalpos, num3, num2);
				DrawCell(g, cellprintarea2, style2, cell, startlocation, format, lines);
			}
			num += pageset.colwidths[i];
		}
		return num2;
	}

	private bool DrawOwnerDrawCell(Graphics g, int rowindex, int columnindex, RectangleF rectf, DataGridViewCellStyle style)
	{
		DGVCellDrawingEventArgs e = new DGVCellDrawingEventArgs(g, rectf, style, rowindex, columnindex);
		OnCellOwnerDraw(e);
		return e.Handled;
	}

	private void DrawCell(Graphics g, RectangleF cellprintarea, DataGridViewCellStyle style, DataGridViewCell cell, float startlocation, StringFormat cellformat, Pen lines)
	{
		if (DrawOwnerDrawCell(g, cell.RowIndex, cell.ColumnIndex, cellprintarea, style))
		{
			return;
		}
		RectangleF clipBounds = g.ClipBounds;
		g.FillRectangle(new SolidBrush(style.BackColor), cellprintarea);
		RectangleF rectangleF = new RectangleF(cellprintarea.X + (float)style.Padding.Left, cellprintarea.Y + (float)style.Padding.Top, cellprintarea.Width - (float)style.Padding.Right - (float)style.Padding.Left, cellprintarea.Height - (float)style.Padding.Bottom - (float)style.Padding.Top);
		g.SetClip(cellprintarea);
		RectangleF rectangleF2 = new RectangleF(rectangleF.X, rectangleF.Y - startlocation, rectangleF.Width, rectangleF.Height + startlocation);
		if (0 <= cell.RowIndex && 0 <= cell.ColumnIndex)
		{
			if ("DataGridViewImageCell" == dgv.Columns[cell.ColumnIndex].CellType.Name)
			{
				DrawImageCell(g, (DataGridViewImageCell)cell, rectangleF2);
			}
			else if ("DataGridViewCheckBoxCell" == dgv.Columns[cell.ColumnIndex].CellType.Name)
			{
				DrawCheckBoxCell(g, (DataGridViewCheckBoxCell)cell, rectangleF2);
			}
			else
			{
				g.DrawString(cell.FormattedValue.ToString(), style.Font, new SolidBrush(style.ForeColor), rectangleF2, cellformat);
			}
		}
		else
		{
			g.DrawString(cell.FormattedValue.ToString(), style.Font, new SolidBrush(style.ForeColor), rectangleF2, cellformat);
		}
		g.SetClip(clipBounds);
		if (dgv.CellBorderStyle != DataGridViewCellBorderStyle.None)
		{
			g.DrawRectangle(lines, cellprintarea.X, cellprintarea.Y, cellprintarea.Width, cellprintarea.Height);
		}
	}

	private void DrawCheckBoxCell(Graphics g, DataGridViewCheckBoxCell checkboxcell, RectangleF rectf)
	{
		Image image = new Bitmap((int)rectf.Width, (int)rectf.Height);
		Graphics graphics = Graphics.FromImage(image);
		CheckBoxState state = CheckBoxState.UncheckedNormal;
		if (checkboxcell.ThreeState)
		{
			if ((CheckState)checkboxcell.EditedFormattedValue == CheckState.Checked)
			{
				state = CheckBoxState.CheckedNormal;
			}
			else if ((CheckState)checkboxcell.EditedFormattedValue == CheckState.Indeterminate)
			{
				state = CheckBoxState.MixedNormal;
			}
		}
		else if ((bool)checkboxcell.EditedFormattedValue)
		{
			state = CheckBoxState.CheckedNormal;
		}
		Size glyphSize = CheckBoxRenderer.GetGlyphSize(graphics, state);
		int num = ((int)rectf.Width - glyphSize.Width) / 2;
		int num2 = ((int)rectf.Height - glyphSize.Height) / 2;
		CheckBoxRenderer.DrawCheckBox(graphics, new Point(num, num2), state);
		switch (checkboxcell.InheritedStyle.Alignment)
		{
		case DataGridViewContentAlignment.BottomCenter:
			rectf.Y += num2;
			break;
		case DataGridViewContentAlignment.BottomLeft:
			rectf.X -= num;
			rectf.Y += num2;
			break;
		case DataGridViewContentAlignment.BottomRight:
			rectf.X += num;
			rectf.Y += num2;
			break;
		case DataGridViewContentAlignment.MiddleLeft:
			rectf.X -= num;
			break;
		case DataGridViewContentAlignment.MiddleRight:
			rectf.X += num;
			break;
		case DataGridViewContentAlignment.TopCenter:
			rectf.Y -= num2;
			break;
		case DataGridViewContentAlignment.TopLeft:
			rectf.X -= num;
			rectf.Y -= num2;
			break;
		case DataGridViewContentAlignment.TopRight:
			rectf.X += num;
			rectf.Y -= num2;
			break;
		}
		g.DrawImage(image, rectf);
		graphics.Dispose();
		image.Dispose();
	}

	private void DrawImageCell(Graphics g, DataGridViewImageCell imagecell, RectangleF rectf)
	{
		if (imagecell.Value == null || typeof(DBNull) == imagecell.Value.GetType())
		{
			return;
		}
		Image image;
		if ("Image" == imagecell.ValueType.Name)
		{
			image = (Image)imagecell.Value;
		}
		else
		{
			if (!("Byte[]" == imagecell.ValueType.Name))
			{
				throw new Exception($"Unknown image cell underlying type: {imagecell.ValueType.Name} in column {imagecell.ColumnIndex}");
			}
			ImageConverter imageConverter = new ImageConverter();
			image = (Image)imageConverter.ConvertFrom((byte[])imagecell.Value);
		}
		Rectangle rectangle = default;
		int num = 0;
		int num2 = 0;
		if (DataGridViewImageCellLayout.Normal == imagecell.ImageLayout || imagecell.ImageLayout == DataGridViewImageCellLayout.NotSet)
		{
			num = image.Width - (int)rectf.Width;
			num2 = image.Height - (int)rectf.Height;
			if (0 > num)
			{
				int num3 = (rectangle.Width = image.Width);
				rectf.Width = num3;
			}
			else
			{
				rectangle.Width = (int)rectf.Width;
			}
			if (0 > num2)
			{
				int num3 = (rectangle.Height = image.Height);
				rectf.Height = num3;
			}
			else
			{
				rectangle.Height = (int)rectf.Height;
			}
		}
		else if (DataGridViewImageCellLayout.Stretch == imagecell.ImageLayout)
		{
			rectangle.Width = image.Width;
			rectangle.Height = image.Height;
			num = 0;
			num2 = 0;
		}
		else
		{
			rectangle.Width = image.Width;
			rectangle.Height = image.Height;
			float num4 = rectf.Height / (float)rectangle.Height;
			float num5 = rectf.Width / (float)rectangle.Width;
			float num6;
			if (num4 > num5)
			{
				num6 = num5;
				num = 0;
				num2 = (int)((float)rectangle.Height * num6 - rectf.Height);
			}
			else
			{
				num6 = num4;
				num2 = 0;
				num = (int)((float)rectangle.Width * num6 - rectf.Width);
			}
			rectf.Width = (float)rectangle.Width * num6;
			rectf.Height = (float)rectangle.Height * num6;
		}
		switch (imagecell.InheritedStyle.Alignment)
		{
		case DataGridViewContentAlignment.BottomCenter:
			if (0 > num2)
			{
				rectf.Y -= num2;
			}
			else
			{
				rectangle.Y = num2;
			}
			if (0 > num)
			{
				rectf.X -= num / 2;
			}
			else
			{
				rectangle.X = num / 2;
			}
			break;
		case DataGridViewContentAlignment.BottomLeft:
			if (0 > num2)
			{
				rectf.Y -= num2;
			}
			else
			{
				rectangle.Y = num2;
			}
			rectangle.X = 0;
			break;
		case DataGridViewContentAlignment.BottomRight:
			if (0 > num2)
			{
				rectf.Y -= num2;
			}
			else
			{
				rectangle.Y = num2;
			}
			if (0 > num)
			{
				rectf.X -= num;
			}
			else
			{
				rectangle.X = num;
			}
			break;
		case DataGridViewContentAlignment.MiddleCenter:
			if (0 > num2)
			{
				rectf.Y -= num2 / 2;
			}
			else
			{
				rectangle.Y = num2 / 2;
			}
			if (0 > num)
			{
				rectf.X -= num / 2;
			}
			else
			{
				rectangle.X = num / 2;
			}
			break;
		case DataGridViewContentAlignment.MiddleLeft:
			if (0 > num2)
			{
				rectf.Y -= num2 / 2;
			}
			else
			{
				rectangle.Y = num2 / 2;
			}
			rectangle.X = 0;
			break;
		case DataGridViewContentAlignment.MiddleRight:
			if (0 > num2)
			{
				rectf.Y -= num2 / 2;
			}
			else
			{
				rectangle.Y = num2 / 2;
			}
			if (0 > num)
			{
				rectf.X -= num;
			}
			else
			{
				rectangle.X = num;
			}
			break;
		case DataGridViewContentAlignment.TopCenter:
			rectangle.Y = 0;
			if (0 > num)
			{
				rectf.X -= num / 2;
			}
			else
			{
				rectangle.X = num / 2;
			}
			break;
		case DataGridViewContentAlignment.TopLeft:
			rectangle.Y = 0;
			rectangle.X = 0;
			break;
		case DataGridViewContentAlignment.TopRight:
			rectangle.Y = 0;
			if (0 > num)
			{
				rectf.X -= num;
			}
			else
			{
				rectangle.X = num;
			}
			break;
		case DataGridViewContentAlignment.NotSet:
			if (0 > num2)
			{
				rectf.Y -= num2 / 2;
			}
			else
			{
				rectangle.Y = num2 / 2;
			}
			if (0 > num)
			{
				rectf.X -= num / 2;
			}
			else
			{
				rectangle.X = num / 2;
			}
			break;
		}
		g.DrawImage(image, rectf, rectangle, GraphicsUnit.Pixel);
	}
}
