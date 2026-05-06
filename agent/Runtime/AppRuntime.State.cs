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
    internal sealed partial class AppRuntime
    {
        private bool ConsumeRecoveredJob(string jobId)
        {
            lock (_recoveredJobIdsSync)
            {
                return _recoveredJobIds.Remove(jobId);
            }
        }

        private void FinalizeTerminalJob(string jobId, string status, string actualRecipient, SenderDetails senderDetails, string detail)
        {
            TryRemovePrinterQueueEntry(jobId);
            TryShowUserNotification(jobId, status, actualRecipient, senderDetails, detail);
            RequestRecycleIfUiResourcesAreHigh("completed job " + jobId);
        }

        private void RequestAgentRecycle(string reason)
        {
            RequestAgentRecycle(reason, false);
        }

        private void LogRuntimeMailPosture()
        {
            bool directSendAllowed = _config != null && _config.Mail != null && _config.Mail.IsDirectSendAllowed();
            string sendMode = _config != null && _config.Mail != null && !string.IsNullOrWhiteSpace(_config.Mail.SendMode)
                ? _config.Mail.SendMode
                : "Display";
            Log("Mail posture: Outlook COM handoff only; SendMode=" + sendMode + "; AllowDirectSend=" + (directSendAllowed ? "true" : "false") + ".");
        }

        private void RequestAgentRecycle(string reason, bool mayLeavePendingJobs)
        {
            lock (_recycleSync)
            {
                _recycleRequested = true;
                _recycleMayLeavePendingJobs = _recycleMayLeavePendingJobs || mayLeavePendingJobs;
                _recycleReason = string.IsNullOrWhiteSpace(reason) ? "unspecified reason" : reason;
            }
        }

        private void RequestRecycleIfUiResourcesAreHigh(string reason)
        {
            try
            {
                using (Process current = Process.GetCurrentProcess())
                {
                    const long privateBytesRecycleThreshold = 180L * 1024L * 1024L;
                    const int handleRecycleThreshold = 1000;
                    if (current.PrivateMemorySize64 >= privateBytesRecycleThreshold || current.HandleCount >= handleRecycleThreshold)
                    {
                        RequestAgentRecycle(reason + " left the agent at " +
                            (current.PrivateMemorySize64 / (1024L * 1024L)).ToString(CultureInfo.InvariantCulture) +
                            " MB private memory and " +
                            current.HandleCount.ToString(CultureInfo.InvariantCulture) +
                            " handles");
                    }
                }
            }
            catch
            {
            }
        }

        private bool TryRecycleAfterBatch()
        {
            string reason;
            bool mayLeavePendingJobs;
            lock (_recycleSync)
            {
                if (!_recycleRequested)
                {
                    return false;
                }

                reason = _recycleReason;
                mayLeavePendingJobs = _recycleMayLeavePendingJobs;
                _recycleRequested = false;
                _recycleMayLeavePendingJobs = false;
                _recycleReason = null;
            }

            if (RecipientPicker.HasActiveWindow() || (!mayLeavePendingJobs && CountPendingJobs() > 0))
            {
                lock (_recycleSync)
                {
                    _recycleRequested = true;
                    _recycleMayLeavePendingJobs = _recycleMayLeavePendingJobs || mayLeavePendingJobs;
                    _recycleReason = reason;
                }

                return false;
            }

            try
            {
                ReleaseInstanceLock();
                StartReplacementAgent();
                Log("Recycled printRxer agent after " + reason + ".");
                return true;
            }
            catch (Exception ex)
            {
                Log("Agent recycle was requested after " + reason + " but replacement launch failed: " + ex.Message, "WARN");
                return false;
            }
        }

        private void ReleaseInstanceLock()
        {
            RuntimeInstanceLock instanceLock = _instanceLock;
            _instanceLock = null;
            if (instanceLock != null)
            {
                instanceLock.Dispose();
            }
        }

        private static void StartReplacementAgent()
        {
            string[] args = Environment.GetCommandLineArgs();
            string executablePath = args.Length > 0 ? args[0] : null;
            if (string.IsNullOrWhiteSpace(executablePath))
            {
                executablePath = Process.GetCurrentProcess().MainModule.FileName;
            }

            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = executablePath,
                UseShellExecute = false,
                WorkingDirectory = AppDomain.CurrentDomain.BaseDirectory,
                CreateNoWindow = true
            };

            for (int index = 1; index < args.Length; index++)
            {
                startInfo.Arguments += (startInfo.Arguments.Length == 0 ? string.Empty : " ") + QuoteCommandLineArgument(args[index]);
            }

            Process.Start(startInfo);
        }

        private static string QuoteCommandLineArgument(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return "\"\"";
            }

            if (value.IndexOfAny(new[] { ' ', '\t', '"' }) < 0)
            {
                return value;
            }

            return "\"" + value.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
        }

        private void TryShowQueuedPickerReminder()
        {
            DateTime now = DateTime.UtcNow;
            lock (_pickerReminderSync)
            {
                if (now - _lastPickerReminderUtc < TimeSpan.FromSeconds(15))
                {
                    return;
                }

                _lastPickerReminderUtc = now;
            }

            int pendingJobCount = CountPendingJobs();
            string detail = pendingJobCount > 1
                ? "The Choose Recipient window is open. Finish it to continue " + pendingJobCount.ToString(CultureInfo.InvariantCulture) + " print jobs."
                : "The Choose Recipient window is open. Finish it to continue the current print job.";

            Log("Re-surfaced the active recipient picker because more print activity arrived: " + detail);
        }

        private void TryRemovePrinterQueueEntry(string jobId)
        {
            int printerJobId;
            if (!TryExtractPrinterJobId(jobId, out printerJobId) || _config.Printer == null || string.IsNullOrWhiteSpace(_config.Printer.Name))
            {
                return;
            }

            IntPtr printerHandle = IntPtr.Zero;

            try
            {
                if (!PrintSpoolerNativeMethods.OpenPrinter(_config.Printer.Name, out printerHandle, IntPtr.Zero))
                {
                    throw new InvalidOperationException("OpenPrinter failed with Win32 error " + Marshal.GetLastWin32Error().ToString(CultureInfo.InvariantCulture) + ".");
                }

                if (!PrintSpoolerNativeMethods.SetJob(printerHandle, printerJobId, 0, IntPtr.Zero, PrintSpoolerNativeMethods.JOB_CONTROL_DELETE))
                {
                    throw new InvalidOperationException("SetJob(JOB_CONTROL_DELETE) failed with Win32 error " + Marshal.GetLastWin32Error().ToString(CultureInfo.InvariantCulture) + ".");
                }

                Log("Cleared Windows printer queue entry " + printerJobId.ToString(CultureInfo.InvariantCulture) + " for job " + jobId + ".");
            }
            catch (Exception ex)
            {
                Log("Unable to clear Windows printer queue entry for " + jobId + ": " + ex.Message, "WARN");
            }
            finally
            {
                if (printerHandle != IntPtr.Zero)
                {
                    PrintSpoolerNativeMethods.ClosePrinter(printerHandle);
                }
            }
        }

        private void TryShowUserNotification(string jobId, string status, string actualRecipient, SenderDetails senderDetails, string detail)
        {
            string title;
            FormsToolTipIcon icon;
            if (string.Equals(status, "Sent", StringComparison.OrdinalIgnoreCase))
            {
                title = "MN-CMS Healthmail Prescription sent";
                icon = FormsToolTipIcon.Info;
            }
            else if (string.Equals(status, "Failed", StringComparison.OrdinalIgnoreCase))
            {
                title = "MN-CMS Healthmail Prescription failed";
                icon = FormsToolTipIcon.Error;
            }
            else
            {
                title = "MN-CMS Healthmail Prescription update";
                icon = FormsToolTipIcon.Info;
            }

            List<string> lines = new List<string>();
            lines.Add("Job: " + jobId);
            if (senderDetails != null && !string.IsNullOrWhiteSpace(senderDetails.Summary))
            {
                lines.Add("From: " + senderDetails.Summary);
            }
            if (!string.IsNullOrWhiteSpace(actualRecipient))
            {
                lines.Add("To: " + actualRecipient);
            }
            if (!string.IsNullOrWhiteSpace(status))
            {
                lines.Add("Status: " + status);
            }
            if (!string.IsNullOrWhiteSpace(detail))
            {
                lines.Add(detail);
            }

            string message = BuildNotificationMessage(lines, 220);
            TryShowDesktopNotification(title, message, icon, jobId);
        }

        private void TryShowDesktopNotification(string title, string message, FormsToolTipIcon icon, string notificationKey)
        {
            ThreadPool.QueueUserWorkItem(delegate
            {
                FormsNotifyIcon notifyIcon = null;
                try
                {
                    notifyIcon = new FormsNotifyIcon();
                    notifyIcon.Icon = icon == FormsToolTipIcon.Error ? DrawingSystemIcons.Error : DrawingSystemIcons.Information;
                    notifyIcon.Text = "MN-CMS Healthmail Prescription";
                    notifyIcon.Visible = true;
                    notifyIcon.BalloonTipTitle = title;
                    notifyIcon.BalloonTipText = message;
                    notifyIcon.BalloonTipIcon = icon;
                    notifyIcon.ShowBalloonTip(5000);
                    Log("Displayed desktop notification for " + notificationKey + ".");
                    Thread.Sleep(6000);
                }
                catch (Exception ex)
                {
                    Log("Unable to show desktop notification for " + notificationKey + ": " + ex.Message, "WARN");
                }
                finally
                {
                    if (notifyIcon != null)
                    {
                        notifyIcon.Visible = false;
                        notifyIcon.Dispose();
                    }
                }
            });
        }

        private int CountPendingJobs()
        {
            int count = 0;

            try
            {
                count += Directory.GetDirectories(_paths.Spool).Length;
            }
            catch
            {
            }

            try
            {
                count += Directory.GetDirectories(_paths.Incoming).Length;
            }
            catch
            {
            }

            try
            {
                count += Directory.GetDirectories(_paths.Processing).Length;
            }
            catch
            {
            }

            return count;
        }

        private static string BuildNotificationMessage(List<string> lines, int maxLength)
        {
            StringBuilder builder = new StringBuilder();
            foreach (string rawLine in lines.Where(line => !string.IsNullOrWhiteSpace(line)))
            {
                string line = rawLine.Trim();
                int projectedLength = builder.Length + (builder.Length > 0 ? 2 : 0) + line.Length;
                if (projectedLength > maxLength)
                {
                    int remaining = maxLength - builder.Length - (builder.Length > 0 ? 2 : 0);
                    if (remaining > 3)
                    {
                        if (builder.Length > 0)
                        {
                            builder.Append("\r\n");
                        }

                        builder.Append(line.Substring(0, remaining - 3));
                        builder.Append("...");
                    }

                    break;
                }

                if (builder.Length > 0)
                {
                    builder.Append("\r\n");
                }

                builder.Append(line);
            }

            return builder.ToString();
        }

        private static bool TryExtractPrinterJobId(string jobId, out int printerJobId)
        {
            printerJobId = 0;
            Match match = Regex.Match(jobId ?? string.Empty, @"(?:^|-)job(?<id>\d+)(?:-|$)", RegexOptions.IgnoreCase);
            if (!match.Success)
            {
                return false;
            }

            return int.TryParse(match.Groups["id"].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out printerJobId);
        }

        private void ValidateRuntimeSecurity()
        {
            PathSecurityUtilities.ValidateRuntimePaths(_paths, _config, _configPath);
        }

        private void PruneArchivedJobs()
        {
            if (_config.Processing == null || _config.Processing.ArchiveRetentionDays <= 0)
            {
                return;
            }

            DateTime cutoffUtc = DateTime.UtcNow.AddDays(-_config.Processing.ArchiveRetentionDays);
            foreach (string archivePath in new[] { _paths.Drafts, _paths.Sent, _paths.Unmatched, _paths.Failed })
            {
                foreach (string directoryPath in Directory.GetDirectories(archivePath))
                {
                    try
                    {
                        DirectoryInfo info = new DirectoryInfo(directoryPath);
                        if (info.LastWriteTimeUtc >= cutoffUtc)
                        {
                            continue;
                        }

                        Directory.Delete(directoryPath, true);
                        Log("Pruned archived job folder due to retention policy: " + info.Name);
                    }
                    catch (Exception ex)
                    {
                        Log("Unable to prune archived job folder '" + directoryPath + "': " + ex.Message, "WARN");
                    }
                }
            }
        }

        private void EnsureMinimumFreeDiskSpace(long requestedBytes)
        {
            long reserveBytes = _config.Processing != null ? _config.Processing.MinimumFreeDiskBytes : 0;
            DriveInfo drive = new DriveInfo(Path.GetPathRoot(_paths.Root));
            // Keep a reserve floor so rendering and metadata writes fail closed
            // instead of exhausting the system drive mid-job.
            if (drive.AvailableFreeSpace < requestedBytes + reserveBytes)
            {
                throw new IOException("Not enough free disk space is available to safely process this job.");
            }
        }

        private static string ResolveAbsolutePath(string basePath, string path)
        {
            string expanded = Environment.ExpandEnvironmentVariables(path ?? string.Empty);
            if (Path.IsPathRooted(expanded))
            {
                return Path.GetFullPath(expanded);
            }

            return Path.GetFullPath(Path.Combine(basePath, expanded));
        }

        private static string ExpandTemplateStatic(string template, Dictionary<string, string> tokens)
        {
            string result = template ?? string.Empty;
            if (tokens != null)
            {
                foreach (KeyValuePair<string, string> pair in tokens)
                {
                    result = result.Replace("{" + pair.Key + "}", pair.Value ?? string.Empty);
                }
            }

            return result;
        }

        private static string GetTokenStatic(Dictionary<string, string> tokens, string key, string fallback)
        {
            if (tokens != null && tokens.ContainsKey(key) && !string.IsNullOrWhiteSpace(tokens[key]))
            {
                return tokens[key];
            }

            return fallback ?? string.Empty;
        }

        private static string FirstNonEmpty(params string[] values)
        {
            foreach (string value in values)
            {
                if (!string.IsNullOrWhiteSpace(value))
                {
                    return value.Trim();
                }
            }

            return string.Empty;
        }

        private static string SanitizeFileComponent(string value)
        {
            string cleaned = Regex.Replace((value ?? string.Empty).Trim(), @"\s+", "-");
            cleaned = string.Concat(cleaned.Where(ch => !Path.GetInvalidFileNameChars().Contains(ch)));
            cleaned = cleaned.Trim('-', '.', ' ');
            return string.IsNullOrWhiteSpace(cleaned) ? string.Empty : cleaned;
        }

        private static string SanitizeFileName(string value)
        {
            string extension = Path.GetExtension(value ?? string.Empty);
            string stem = Path.GetFileNameWithoutExtension(value ?? string.Empty);
            stem = SanitizeFileComponent(stem);
            extension = string.IsNullOrWhiteSpace(extension) ? ".pdf" : extension;
            extension = "." + string.Concat(extension.TrimStart('.').Where(ch => char.IsLetterOrDigit(ch)));
            if (string.IsNullOrWhiteSpace(stem))
            {
                stem = "Rx";
            }

            return stem + extension;
        }

        private void WriteJson(string path, object data)
        {
            JsonUtilities.SerializeToFile(path, data);
        }

        private void ReloadRecipients()
        {
            RefreshRecipientCache(forceReload: true);
        }

        private List<RecipientRecord> GetRecipientSnapshot()
        {
            RefreshRecipientCache(forceReload: false);
            lock (_recipientCacheSync)
            {
                return new List<RecipientRecord>(_recipients ?? new List<RecipientRecord>());
            }
        }

        private void RefreshRecipientCache(bool forceReload)
        {
            string warningMessage;
            string sourcePath = RecipientRecord.InspectDataSource(_configPath, _config, out warningMessage);
            FileInfo sourceInfo = new FileInfo(sourcePath);
            if (!sourceInfo.Exists)
            {
                throw new FileNotFoundException("Recipient data file not found.", sourcePath);
            }

            lock (_recipientCacheSync)
            {
                bool cacheHit =
                    !forceReload &&
                    _recipients != null &&
                    string.Equals(_recipientSourcePath, sourceInfo.FullName, StringComparison.OrdinalIgnoreCase) &&
                    _recipientSourceLastWriteTimeUtc == sourceInfo.LastWriteTimeUtc &&
                    _recipientSourceLength == sourceInfo.Length;

                if (cacheHit)
                {
                    return;
                }

                Stopwatch reloadStopwatch = Stopwatch.StartNew();
                _recipients = RecipientRecord.Load(_configPath, _config, out warningMessage);
                _recipientSourcePath = sourceInfo.FullName;
                _recipientSourceLastWriteTimeUtc = sourceInfo.LastWriteTimeUtc;
                _recipientSourceLength = sourceInfo.Length;

                Log("Recipient cache ready (" +
                    _recipients.Count.ToString(CultureInfo.InvariantCulture) +
                    " recipients from " +
                    Path.GetFileName(sourceInfo.FullName) +
                    ", loaded in " +
                    reloadStopwatch.ElapsedMilliseconds.ToString(CultureInfo.InvariantCulture) +
                    " ms).");
                if (!string.IsNullOrWhiteSpace(warningMessage))
                {
                    Log(warningMessage, "WARN");
                }
            }
        }

    }
}
