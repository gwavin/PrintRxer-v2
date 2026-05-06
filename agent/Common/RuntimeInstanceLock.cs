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
    internal sealed class RuntimeInstanceLock : IDisposable
    {
        private readonly FileStream _lockStream;
        private bool _disposed;

        private RuntimeInstanceLock(FileStream lockStream)
        {
            _lockStream = lockStream;
        }

        public static RuntimeInstanceLock TryAcquire(string workingRoot, out string reason)
        {
            return TryAcquire(workingRoot, "runtime.lock", out reason);
        }

        public static RuntimeInstanceLock TryAcquire(string workingRoot, string lockFileName, out string reason)
        {
            reason = null;
            if (string.IsNullOrWhiteSpace(workingRoot))
            {
                reason = "working root is not configured";
                return null;
            }

            Directory.CreateDirectory(workingRoot);
            string safeLockFileName = string.IsNullOrWhiteSpace(lockFileName) ? "runtime.lock" : lockFileName;
            string lockPath = Path.Combine(workingRoot, safeLockFileName);

            try
            {
                FileStream stream = new FileStream(lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
                stream.SetLength(0);
                byte[] content = Encoding.UTF8.GetBytes(
                    "ProcessId=" + Process.GetCurrentProcess().Id.ToString(CultureInfo.InvariantCulture) + Environment.NewLine +
                    "StartedAt=" + DateTimeOffset.Now.ToString("o", CultureInfo.InvariantCulture) + Environment.NewLine);
                stream.Write(content, 0, content.Length);
                stream.Flush(true);
                return new RuntimeInstanceLock(stream);
            }
            catch (IOException ex)
            {
                reason = "another printRxer agent already holds " + lockPath + ": " + ex.Message;
                return null;
            }
            catch (UnauthorizedAccessException ex)
            {
                reason = "runtime lock could not be opened at " + lockPath + ": " + ex.Message;
                return null;
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            if (_lockStream != null)
            {
                _lockStream.Dispose();
            }
        }
    }
}
