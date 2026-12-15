using System;
using System.Drawing;
using System.Windows.Forms;

namespace DGVPrinterHelper;

public class DGVCellDrawingEventArgs : EventArgs
{
	public Graphics g;

	public RectangleF DrawingBounds;

	public DataGridViewCellStyle CellStyle;

	public int row;

	public int column;

	public bool Handled;

	public DGVCellDrawingEventArgs(Graphics g, RectangleF bounds, DataGridViewCellStyle style, int row, int column)
	{
		this.g = g;
		DrawingBounds = bounds;
		CellStyle = style;
		this.row = row;
		this.column = column;
		Handled = false;
	}
}
