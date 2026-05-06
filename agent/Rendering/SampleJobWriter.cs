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
    internal static class SampleJobWriter
    {
        public static void WriteXps(string xpsPath, IList<string> lines)
        {
            FixedDocument document = new FixedDocument();
            document.DocumentPaginator.PageSize = new Size(816, 1056);

            FixedPage page = new FixedPage();
            page.Width = 816;
            page.Height = 1056;
            page.Background = Brushes.White;

            double top = 96;
            foreach (string line in lines)
            {
                TextBlock textBlock = new TextBlock();
                textBlock.Text = line;
                textBlock.FontSize = 18;
                textBlock.Foreground = Brushes.Black;
                FixedPage.SetLeft(textBlock, 72);
                FixedPage.SetTop(textBlock, top);
                page.Children.Add(textBlock);
                top += 32;
            }

            PageContent pageContent = new PageContent();
            ((IAddChild)pageContent).AddChild(page);
            document.Pages.Add(pageContent);

            if (File.Exists(xpsPath))
            {
                File.Delete(xpsPath);
            }

            using (Package package = Package.Open(xpsPath, FileMode.CreateNew, FileAccess.ReadWrite))
            using (XpsDocument xpsDocument = new XpsDocument(package, CompressionOption.Maximum, xpsPath))
            {
                XpsDocumentWriter writer = XpsDocument.CreateXpsDocumentWriter(xpsDocument);
                writer.Write(document.DocumentPaginator);
            }
        }
    }
}
