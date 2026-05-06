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
    internal enum SelfTestStatus
    {
        Passed,
        Warning,
        Failed
    }

    internal sealed class SelfTestCheckResult
    {
        public string Name { get; set; }
        public SelfTestStatus Status { get; set; }
        public string Details { get; set; }
    }

    internal sealed class RecipientValidationIssue
    {
        public string Severity { get; set; }
        public string Code { get; set; }
        public string Details { get; set; }
    }

    internal sealed class RecipientValidationReport
    {
        public string SelectedPath { get; set; }
        public int ActiveRecipientCount { get; set; }
        public int InactiveRowCount { get; set; }
        public int ErrorCount { get; set; }
        public int WarningCount { get; set; }
        public int InfoCount { get; set; }
        public List<RecipientValidationIssue> Issues { get; set; }
    }

}
