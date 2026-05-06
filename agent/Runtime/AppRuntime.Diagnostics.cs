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
        private void RecoverStaleProcessingJobs()
        {
            TimeSpan staleThreshold = TimeSpan.FromMinutes(2);
            foreach (string processingDirectory in Directory.GetDirectories(_paths.Processing))
            {
                DirectoryInfo info = new DirectoryInfo(processingDirectory);
                bool predatesCurrentSession = info.LastWriteTimeUtc < _sessionStartedUtc.AddSeconds(-1);
                bool exceededStaleThreshold = DateTime.UtcNow - info.LastWriteTimeUtc >= staleThreshold;
                if (!predatesCurrentSession && !exceededStaleThreshold)
                {
                    continue;
                }

                string recoveredDirectory = Path.Combine(_paths.Incoming, Path.GetFileName(processingDirectory));
                if (Directory.Exists(recoveredDirectory))
                {
                    recoveredDirectory = recoveredDirectory + "-" + RandomNameUtilities.CreateHexSuffix(2);
                }

                Directory.Move(processingDirectory, recoveredDirectory);
                lock (_recoveredJobIdsSync)
                {
                    _recoveredJobIds.Add(Path.GetFileName(recoveredDirectory));
                }
                string reason = predatesCurrentSession ? "from previous worker session" : "after stale threshold";
                Log("Recovered stale job from processing back to incoming " + reason + ": " + Path.GetFileName(recoveredDirectory));
            }
        }

        private void Log(string message)
        {
            Log(message, "INFO");
        }

        private void Log(string message, string level)
        {
            string timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            string line = string.Format(CultureInfo.InvariantCulture, "{0} [{1}] {2}", timestamp, level, message);
            try
            {
                lock (_logSync)
                {
                    RotateLogIfNeeded(_paths.LogFile, _config.Logging.MaxLogBytes, _config.Logging.MaxLogFiles);
                    File.AppendAllText(_paths.LogFile, line + Environment.NewLine, Encoding.UTF8);
                }
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }

            if (_config.Logging.VerboseConsole)
            {
                try
                {
                    if (string.Equals(level, "ERROR", StringComparison.OrdinalIgnoreCase))
                    {
                        Console.Error.WriteLine(line);
                    }
                    else
                    {
                        Console.WriteLine(line);
                    }
                }
                catch (IOException)
                {
                }
                catch (InvalidOperationException)
                {
                }
            }
        }

        internal static void RotateLogIfNeeded(string logFile, long maxLogBytes, int maxLogFiles)
        {
            if (string.IsNullOrWhiteSpace(logFile) || maxLogBytes <= 0 || !File.Exists(logFile))
            {
                return;
            }

            try
            {
                FileInfo activeLog = new FileInfo(logFile);
                if (activeLog.Length <= maxLogBytes)
                {
                    return;
                }

                string directory = Path.GetDirectoryName(logFile);
                if (!string.IsNullOrWhiteSpace(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                if (maxLogFiles <= 0)
                {
                    File.Delete(logFile);
                    return;
                }

                string oldestLog = GetRotatedLogPath(logFile, maxLogFiles);
                if (File.Exists(oldestLog))
                {
                    File.Delete(oldestLog);
                }

                for (int index = maxLogFiles - 1; index >= 1; index--)
                {
                    string source = GetRotatedLogPath(logFile, index);
                    if (!File.Exists(source))
                    {
                        continue;
                    }

                    string destination = GetRotatedLogPath(logFile, index + 1);
                    if (File.Exists(destination))
                    {
                        File.Delete(destination);
                    }

                    File.Move(source, destination);
                }

                File.Move(logFile, GetRotatedLogPath(logFile, 1));
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }
        }

        private static string GetRotatedLogPath(string logFile, int index)
        {
            string directory = Path.GetDirectoryName(logFile);
            string nameWithoutExtension = Path.GetFileNameWithoutExtension(logFile);
            string extension = Path.GetExtension(logFile);
            string rotatedName = nameWithoutExtension + "." + index.ToString(CultureInfo.InvariantCulture) + extension;
            return string.IsNullOrWhiteSpace(directory) ? rotatedName : Path.Combine(directory, rotatedName);
        }

        private static string DescribeException(Exception ex)
        {
            List<string> messages = new List<string>();
            Exception current = ex;
            while (current != null)
            {
                if (!string.IsNullOrWhiteSpace(current.Message))
                {
                    messages.Add(current.Message.Trim());
                }

                current = current.InnerException;
            }

            return string.Join(" | ", messages.Distinct(StringComparer.Ordinal));
        }

        private static string BuildExtractedPreview(string extractedText)
        {
            if (string.IsNullOrWhiteSpace(extractedText))
            {
                return string.Empty;
            }

            string[] lines = extractedText
                .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                .Select(line => line.Trim())
                .Where(line => !string.IsNullOrWhiteSpace(line))
                .Take(12)
                .ToArray();

            return string.Join(Environment.NewLine, lines);
        }

        private static MailSettings CloneMailSettings(MailSettings settings)
        {
            return new MailSettings
            {
                SendMode = settings != null ? settings.SendMode : null,
                UnmatchedMode = settings != null ? settings.UnmatchedMode : null,
                AllowDirectSend = settings != null ? settings.AllowDirectSend : null,
                RecipientOverride = settings != null ? settings.RecipientOverride : null,
                Cc = settings != null ? settings.Cc : null,
                Bcc = settings != null ? settings.Bcc : null,
                SubjectTemplate = settings != null ? settings.SubjectTemplate : null,
                BodyTemplate = settings != null ? settings.BodyTemplate : null,
                AttachmentNameTemplate = settings != null ? settings.AttachmentNameTemplate : null,
                CustomMessage = settings != null ? settings.CustomMessage : null,
                SendUsingAccountSmtp = settings != null ? settings.SendUsingAccountSmtp : null
            };
        }
    }
}
