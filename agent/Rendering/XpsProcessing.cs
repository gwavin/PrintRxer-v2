using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Diagnostics;
using System.IO;
using System.Linq;
using Microsoft.Win32;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.ServiceProcess;
using System.Text;
using System.Threading;
using Microsoft.VisualBasic.FileIO;
using System.IO.Packaging;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Xps;
using System.Windows.Xps.Packaging;
using System.Xml;
using System.Xml.Linq;
using DrawingSystemIcons = System.Drawing.SystemIcons;
using FormsNotifyIcon = System.Windows.Forms.NotifyIcon;
using FormsToolTipIcon = System.Windows.Forms.ToolTipIcon;

namespace PrintRxer.Agent
{
    internal static class XpsTextExtractor
    {
        // This is an XPS package relationship identifier, not a runtime
        // network endpoint.
        private const string FixedRepresentationRelationshipType = "http://schemas.microsoft.com/xps/2005/06/fixedrepresentation";

        public static string ExtractText(string xpsPath)
        {
            StringBuilder builder = new StringBuilder();

            using (Package package = Package.Open(xpsPath, FileMode.Open, FileAccess.Read))
            {
                PackageRelationship relationship = package.GetRelationshipsByType(FixedRepresentationRelationshipType).FirstOrDefault();
                if (relationship == null)
                {
                    throw new InvalidOperationException("The XPS package does not contain a fixed representation relationship.");
                }

                Uri fdseqUri = PackUriHelper.ResolvePartUri(new Uri("/", UriKind.Relative), relationship.TargetUri);
                XDocument fixedDocumentSequence = LoadPartXml(package, fdseqUri);

                foreach (XElement documentReference in fixedDocumentSequence.Descendants().Where(e => e.Name.LocalName == "DocumentReference"))
                {
                    XAttribute sourceAttribute = documentReference.Attributes().FirstOrDefault(a => a.Name.LocalName == "Source");
                    if (sourceAttribute == null)
                    {
                        continue;
                    }

                    Uri fixedDocumentUri = ResolveRelativePartUri(fdseqUri, sourceAttribute.Value);
                    XDocument fixedDocument = LoadPartXml(package, fixedDocumentUri);

                    foreach (XElement pageContent in fixedDocument.Descendants().Where(e => e.Name.LocalName == "PageContent"))
                    {
                        XAttribute pageSourceAttribute = pageContent.Attributes().FirstOrDefault(a => a.Name.LocalName == "Source");
                        if (pageSourceAttribute == null)
                        {
                            continue;
                        }

                        Uri fixedPageUri = ResolveRelativePartUri(fixedDocumentUri, pageSourceAttribute.Value);
                        XDocument fixedPage = LoadPartXml(package, fixedPageUri);

                        foreach (XElement glyph in fixedPage.Descendants().Where(e => e.Name.LocalName == "Glyphs"))
                        {
                            XAttribute unicodeAttribute = glyph.Attributes().FirstOrDefault(a => a.Name.LocalName == "UnicodeString");
                            if (unicodeAttribute != null && !string.IsNullOrWhiteSpace(unicodeAttribute.Value))
                            {
                                builder.AppendLine(unicodeAttribute.Value);
                            }
                        }
                    }
                }
            }

            return builder.ToString().Trim();
        }

        private static Uri ResolveRelativePartUri(Uri sourcePartUri, string target)
        {
            string cleanTarget = target;
            int hashIndex = cleanTarget.IndexOf('#');
            if (hashIndex >= 0)
            {
                cleanTarget = cleanTarget.Substring(0, hashIndex);
            }

            return PackUriHelper.ResolvePartUri(sourcePartUri, new Uri(cleanTarget, UriKind.Relative));
        }

        private static XDocument LoadPartXml(Package package, Uri partUri)
        {
            PackagePart part = package.GetPart(partUri);
            using (Stream stream = part.GetStream(FileMode.Open, FileAccess.Read))
            {
                return XmlUtilities.LoadSafeDocument(stream);
            }
        }
    }

    internal sealed class PdfPageImage
    {
        public byte[] ImageBytes { get; set; }
        public double WidthPoints { get; set; }
        public double HeightPoints { get; set; }
        public int PixelWidth { get; set; }
        public int PixelHeight { get; set; }
    }

    // The PDF path is intentionally local and self-contained: render each XPS
    // page to an image, then write a minimal PDF wrapper without a third-party
    // PDF library.
    internal static class XpsPdfRenderer
    {
        public static void RenderToPdf(string xpsPath, string pdfPath, int dpi, int jpegQuality, int maxPageCount, long maxRenderedPixelsPerPage)
        {
            List<PdfPageImage> pages = new List<PdfPageImage>();

            using (XpsDocument xpsDocument = new XpsDocument(xpsPath, FileAccess.Read))
            {
                FixedDocumentSequence sequence = xpsDocument.GetFixedDocumentSequence();
                DocumentPaginator paginator = ((IDocumentPaginatorSource)sequence).DocumentPaginator;
                if (!paginator.IsPageCountValid)
                {
                    paginator.ComputePageCount();
                }

                if (maxPageCount > 0 && paginator.PageCount > maxPageCount)
                {
                    throw new InvalidOperationException("The XPS document has " + paginator.PageCount.ToString(CultureInfo.InvariantCulture) + " pages, which exceeds the configured maximum of " + maxPageCount.ToString(CultureInfo.InvariantCulture) + ".");
                }

                for (int pageIndex = 0; pageIndex < paginator.PageCount; pageIndex++)
                {
                    DocumentPage page = paginator.GetPage(pageIndex);
                    Size size = page.Size;
                    int pixelWidth = Math.Max(1, (int)Math.Ceiling((size.Width / 96.0) * dpi));
                    int pixelHeight = Math.Max(1, (int)Math.Ceiling((size.Height / 96.0) * dpi));
                    long renderedPixels = (long)pixelWidth * (long)pixelHeight;
                    if (maxRenderedPixelsPerPage > 0 && renderedPixels > maxRenderedPixelsPerPage)
                    {
                        throw new InvalidOperationException("XPS page " + (pageIndex + 1).ToString(CultureInfo.InvariantCulture) + " would render to " + renderedPixels.ToString(CultureInfo.InvariantCulture) + " pixels, which exceeds the configured maximum of " + maxRenderedPixelsPerPage.ToString(CultureInfo.InvariantCulture) + ".");
                    }

                    RenderTargetBitmap bitmap = new RenderTargetBitmap(pixelWidth, pixelHeight, dpi, dpi, PixelFormats.Pbgra32);
                    DrawingVisual visual = new DrawingVisual();
                    using (DrawingContext drawingContext = visual.RenderOpen())
                    {
                        drawingContext.DrawRectangle(Brushes.White, null, new Rect(0, 0, size.Width, size.Height));
                        drawingContext.DrawRectangle(new VisualBrush(page.Visual), null, new Rect(0, 0, size.Width, size.Height));
                    }

                    bitmap.Render(visual);

                    JpegBitmapEncoder encoder = new JpegBitmapEncoder();
                    encoder.QualityLevel = Math.Max(1, Math.Min(100, jpegQuality));
                    encoder.Frames.Add(BitmapFrame.Create(bitmap));

                    using (MemoryStream imageStream = new MemoryStream())
                    {
                        encoder.Save(imageStream);
                        pages.Add(new PdfPageImage
                        {
                            ImageBytes = imageStream.ToArray(),
                            PixelWidth = pixelWidth,
                            PixelHeight = pixelHeight,
                            WidthPoints = size.Width * 72.0 / 96.0,
                            HeightPoints = size.Height * 72.0 / 96.0
                        });
                    }
                }
            }

            MinimalPdfWriter.Write(pdfPath, pages);
        }
    }

    internal static class MinimalPdfWriter
    {
        private sealed class PdfObject
        {
            public string Dictionary { get; set; }
            public byte[] StreamData { get; set; }
            public string PlainContent { get; set; }
        }

        public static void Write(string pdfPath, List<PdfPageImage> pages)
        {
            List<PdfObject> objects = new List<PdfObject>();

            objects.Add(new PdfObject());
            objects.Add(new PdfObject());

            List<int> pageObjectIds = new List<int>();

            for (int i = 0; i < pages.Count; i++)
            {
                PdfPageImage page = pages[i];
                int imageObjectId = AddObject(objects, new PdfObject
                {
                    Dictionary = string.Format(CultureInfo.InvariantCulture,
                        "<< /Type /XObject /Subtype /Image /Width {0} /Height {1} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length {2} >>",
                        page.PixelWidth,
                        page.PixelHeight,
                        page.ImageBytes.Length),
                    StreamData = page.ImageBytes
                });

                string content = string.Format(CultureInfo.InvariantCulture,
                    "q {0:0.###} 0 0 {1:0.###} 0 0 cm /Im{2} Do Q",
                    page.WidthPoints,
                    page.HeightPoints,
                    i + 1);

                int contentObjectId = AddObject(objects, new PdfObject
                {
                    Dictionary = string.Format(CultureInfo.InvariantCulture, "<< /Length {0} >>", Encoding.ASCII.GetByteCount(content)),
                    StreamData = Encoding.ASCII.GetBytes(content)
                });

                int pageObjectId = AddObject(objects, new PdfObject
                {
                    PlainContent = string.Format(CultureInfo.InvariantCulture,
                        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {0:0.###} {1:0.###}] /Resources << /XObject << /Im{2} {3} 0 R >> >> /Contents {4} 0 R >>",
                        page.WidthPoints,
                        page.HeightPoints,
                        i + 1,
                        imageObjectId,
                        contentObjectId)
                });

                pageObjectIds.Add(pageObjectId);
            }

            objects[0] = new PdfObject
            {
                PlainContent = "<< /Type /Catalog /Pages 2 0 R >>"
            };

            StringBuilder kidsBuilder = new StringBuilder();
            for (int i = 0; i < pageObjectIds.Count; i++)
            {
                kidsBuilder.Append(pageObjectIds[i].ToString(CultureInfo.InvariantCulture));
                kidsBuilder.Append(" 0 R ");
            }

            objects[1] = new PdfObject
            {
                PlainContent = string.Format(CultureInfo.InvariantCulture,
                    "<< /Type /Pages /Count {0} /Kids [{1}] >>",
                    pageObjectIds.Count,
                    kidsBuilder.ToString().Trim())
            };

            using (FileStream stream = new FileStream(pdfPath, FileMode.Create, FileAccess.Write))
            {
                List<long> offsets = new List<long>();
                WriteAscii(stream, "%PDF-1.4\n");
                WriteBytes(stream, new byte[] { 0x25, 0xE2, 0xE3, 0xCF, 0xD3, 0x0A });

                for (int objectIndex = 0; objectIndex < objects.Count; objectIndex++)
                {
                    offsets.Add(stream.Position);
                    WriteAscii(stream, string.Format(CultureInfo.InvariantCulture, "{0} 0 obj\n", objectIndex + 1));
                    PdfObject obj = objects[objectIndex];
                    if (obj.StreamData != null)
                    {
                        WriteAscii(stream, obj.Dictionary + "\nstream\n");
                        WriteBytes(stream, obj.StreamData);
                        WriteAscii(stream, "\nendstream\nendobj\n");
                    }
                    else
                    {
                        WriteAscii(stream, obj.PlainContent + "\nendobj\n");
                    }
                }

                long xrefOffset = stream.Position;
                WriteAscii(stream, string.Format(CultureInfo.InvariantCulture, "xref\n0 {0}\n", objects.Count + 1));
                WriteAscii(stream, "0000000000 65535 f \n");
                foreach (long offset in offsets)
                {
                    WriteAscii(stream, offset.ToString("0000000000", CultureInfo.InvariantCulture) + " 00000 n \n");
                }

                WriteAscii(stream, string.Format(CultureInfo.InvariantCulture,
                    "trailer\n<< /Size {0} /Root 1 0 R >>\nstartxref\n{1}\n%%EOF",
                    objects.Count + 1,
                    xrefOffset));
            }
        }

        private static int AddObject(List<PdfObject> objects, PdfObject obj)
        {
            objects.Add(obj);
            return objects.Count;
        }

        private static void WriteAscii(Stream stream, string value)
        {
            WriteBytes(stream, Encoding.ASCII.GetBytes(value));
        }

        private static void WriteBytes(Stream stream, byte[] value)
        {
            stream.Write(value, 0, value.Length);
        }
    }

}
