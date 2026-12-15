using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;

namespace DGVPrinterHelper;

public static class Extensions
{
	public static void DrawImbeddedImage<T>(this IEnumerable<T> list, Graphics g, int pagewidth, int pageheight, Margins margins)
	{
		foreach (T item in list)
		{
			if (item is DGVPrinter.ImbeddedImage)
			{
				DGVPrinter.ImbeddedImage imbeddedImage = (DGVPrinter.ImbeddedImage)Convert.ChangeType(item, typeof(DGVPrinter.ImbeddedImage));
				g.DrawImage(imbeddedImage.theImage, new Rectangle(imbeddedImage.upperleft(pagewidth, pageheight, margins), new Size(imbeddedImage.theImage.Width, imbeddedImage.theImage.Height)));
			}
		}
	}
}
