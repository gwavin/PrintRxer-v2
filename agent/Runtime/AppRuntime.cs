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
        private readonly string _repoRoot;
        private readonly string _configPath;
        private readonly AppConfig _config;
        private readonly WorkingPaths _paths;
        private readonly DateTime _sessionStartedUtc;
        private readonly HashSet<string> _recoveredJobIds;
        private readonly Dictionary<string, DateTime> _ownerMismatchLogTimesUtc;
        private readonly object _recoveredJobIdsSync = new object();
        private readonly object _pickerReminderSync = new object();
        private readonly object _recipientCacheSync = new object();
        private readonly object _recycleSync = new object();
        private readonly object _logSync = new object();
        private DateTime _lastPickerReminderUtc = DateTime.MinValue;
        private bool _recycleRequested;
        private bool _recycleMayLeavePendingJobs;
        private string _recycleReason;
        private List<RecipientRecord> _recipients;
        private string _recipientSourcePath;
        private DateTime _recipientSourceLastWriteTimeUtc;
        private long _recipientSourceLength;
        private RuntimeInstanceLock _instanceLock;

        public AppRuntime(string repoRoot, string configPath, AppConfig config)
        {
            _repoRoot = repoRoot;
            _configPath = configPath;
            _config = config;
            _paths = WorkingPaths.Create(repoRoot, configPath, config);
            _sessionStartedUtc = DateTime.UtcNow;
            _recoveredJobIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            _ownerMismatchLogTimesUtc = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
            _paths.EnsureDirectories();
            ValidateRuntimeSecurity();
        }

        public int Watch()
        {
            string lockFailureReason;
            _instanceLock = RuntimeInstanceLock.TryAcquire(_paths.Root, GetRuntimeLockFileName(), out lockFailureReason);
            if (_instanceLock == null)
            {
                Log("Another printRxer agent is already active for working root " + _paths.Root + "; this instance is exiting. " + lockFailureReason, "WARN");
                return 75;
            }

            Log("Worker started in watch mode.");
            LogRuntimeMailPosture();
            ReloadRecipients();

            using (_instanceLock)
            using (AutoResetEvent incomingJobWake = new AutoResetEvent(false))
            using (FileSystemWatcher incomingWatcher = TryCreateIncomingJobWatcher(incomingJobWake))
            {
                int pollIntervalMilliseconds = GetWatchPollIntervalMilliseconds();
                while (true)
                {
                    PruneArchivedJobs();
                    RecoverStaleProcessingJobs();
                    bool processedAnything = ProcessAvailableStagingJobs();
                    if (!processedAnything)
                    {
                        processedAnything = ProcessAvailableJobs();
                    }
                    if (TryRecycleAfterBatch())
                    {
                        return 75;
                    }

                    if (!processedAnything)
                    {
                        incomingJobWake.WaitOne(pollIntervalMilliseconds);
                    }
                }
            }
        }

        public int ProcessOnce()
        {
            string lockFailureReason;
            _instanceLock = RuntimeInstanceLock.TryAcquire(_paths.Root, GetRuntimeLockFileName(), out lockFailureReason);
            if (_instanceLock == null)
            {
                Log("Another printRxer agent is already active for working root " + _paths.Root + "; process-once is exiting. " + lockFailureReason, "WARN");
                return 75;
            }

            Log("Worker started in process-once mode.");
            LogRuntimeMailPosture();
            ReloadRecipients();
            using (_instanceLock)
            {
                PruneArchivedJobs();
                RecoverStaleProcessingJobs();
                ProcessAvailableStagingJobs();
                ProcessAvailableJobs();
                return 0;
            }
        }

        public int GenerateSampleJob(List<string> lines, string explicitRecipient)
        {
            ReloadRecipients();

            if (lines == null || lines.Count == 0)
            {
                RecipientRecord sampleRecipient = _recipients.FirstOrDefault();
                string recipientName = explicitRecipient;
                if (string.IsNullOrWhiteSpace(recipientName))
                {
                    recipientName = sampleRecipient != null ? sampleRecipient.RecipientName : "Sample Medical Practice";
                }

                lines = new List<string>();
                lines.Add("Prescription test for " + recipientName);
                lines.Add("Attn: " + recipientName);
                if (sampleRecipient != null && sampleRecipient.Aliases.Count > 0)
                {
                    lines.Add(sampleRecipient.Aliases[0]);
                }
            }

            string jobId = DateTime.UtcNow.ToString("yyyyMMdd-HHmmssfff", CultureInfo.InvariantCulture) + "-" + RandomNameUtilities.CreateHexSuffix(4);
            string stagingRoot = Path.Combine(_paths.Root, "spool");
            Directory.CreateDirectory(stagingRoot);
            string stagingFolder = Path.Combine(stagingRoot, jobId);
            string jobFolder = Path.Combine(_paths.Incoming, jobId);
            Directory.CreateDirectory(stagingFolder);

            string xpsPath = Path.Combine(stagingFolder, "job.xps");
            string textPath = Path.Combine(stagingFolder, "sample.txt");

            File.WriteAllLines(textPath, lines.ToArray(), Encoding.UTF8);
            SampleJobWriter.WriteXps(xpsPath, lines);
            WriteJson(Path.Combine(stagingFolder, "metadata.json"), new Dictionary<string, object>
            {
                { "Status", "SampleCreated" },
                { "JobId", jobId },
                { "CreatedAt", DateTimeOffset.Now.ToString("o") }
            });
            Directory.Move(stagingFolder, jobFolder);

            Log("Sample job created at " + jobFolder);
            return 0;
        }

        private bool ProcessAvailableJobs()
        {
            bool processedAnything = false;
            string[] jobDirectories = Directory.GetDirectories(_paths.Incoming);
            Array.Sort(jobDirectories, StringComparer.OrdinalIgnoreCase);

            foreach (string jobDirectory in jobDirectories)
            {
                if (!IsIncomingJobReady(jobDirectory))
                {
                    continue;
                }

                string jobId = Path.GetFileName(jobDirectory);
                if (HasTerminalArchiveForJob(jobId))
                {
                    processedAnything = true;
                    try
                    {
                        ArchiveLateIncomingAfterTerminalJob(jobDirectory, jobId);
                    }
                    catch (Exception ex)
                    {
                        Log("Unable to fail closed late incoming job '" + jobDirectory + "' after existing terminal archive: " + ex.Message, "ERROR");
                    }

                    continue;
                }

                if (IsOwnerMetadataMissingForOwnerMatchMode(jobDirectory))
                {
                    processedAnything = true;
                    try
                    {
                        ArchiveOwnerMetadataMissingJob(jobDirectory, jobId);
                    }
                    catch (Exception ex)
                    {
                        Log("Unable to fail closed ownerless incoming job '" + jobDirectory + "': " + ex.Message, "ERROR");
                    }

                    continue;
                }

                if (!CanCurrentUserProcessJob(jobDirectory, true))
                {
                    continue;
                }

                processedAnything = true;

                try
                {
                    ProcessSingleJob(jobDirectory);
                }
                catch (Exception ex)
                {
                    Log("Top-level job failure in '" + jobDirectory + "': " + ex.Message, "ERROR");
                }
            }

            return processedAnything;
        }

        private bool ProcessAvailableStagingJobs()
        {
            if (RecipientPicker.HasActiveWindow())
            {
                return false;
            }

            string[] jobDirectories;
            try
            {
                jobDirectories = Directory.GetDirectories(_paths.Spool);
            }
            catch
            {
                return false;
            }

            Array.Sort(jobDirectories, StringComparer.OrdinalIgnoreCase);
            foreach (string jobDirectory in jobDirectories)
            {
                string jobId = Path.GetFileName(jobDirectory);
                if (string.IsNullOrWhiteSpace(jobId))
                {
                    continue;
                }

                string incomingJobDirectory = Path.Combine(_paths.Incoming, jobId);
                string processingJobDirectory = Path.Combine(_paths.Processing, jobId);
                if (Directory.Exists(incomingJobDirectory) || Directory.Exists(processingJobDirectory))
                {
                    continue;
                }

                if (IsOwnerMetadataMissingForOwnerMatchMode(jobDirectory))
                {
                    try
                    {
                        ArchiveOwnerMetadataMissingJob(jobDirectory, jobId);
                        return true;
                    }
                    catch (Exception ex)
                    {
                        Log("Unable to fail closed ownerless staging job '" + jobDirectory + "': " + ex.Message, "ERROR");
                    }

                    continue;
                }

                if (!CanCurrentUserProcessJob(jobDirectory, false))
                {
                    continue;
                }

                try
                {
                    ProcessStagingJobWithEarlyPicker(jobDirectory);
                    return true;
                }
                catch (Exception ex)
                {
                    Log("Top-level staging job failure in '" + jobDirectory + "': " + ex.Message, "ERROR");
                }
            }

            return false;
        }

        private FileSystemWatcher TryCreateIncomingJobWatcher(AutoResetEvent wakeEvent)
        {
            try
            {
                FileSystemWatcher watcher = new FileSystemWatcher(_paths.Root);
                watcher.IncludeSubdirectories = true;
                watcher.NotifyFilter =
                    NotifyFilters.CreationTime |
                    NotifyFilters.DirectoryName |
                    NotifyFilters.FileName |
                    NotifyFilters.LastWrite;

                FileSystemEventHandler signalHandler = delegate
                {
                    // A hidden picker blocks later jobs by design; new print activity should re-surface it.
                    if (RecipientPicker.BringActiveWindowForward())
                    {
                        TryShowQueuedPickerReminder();
                    }
                    wakeEvent.Set();
                };
                RenamedEventHandler renamedHandler = delegate
                {
                    if (RecipientPicker.BringActiveWindowForward())
                    {
                        TryShowQueuedPickerReminder();
                    }
                    wakeEvent.Set();
                };
                watcher.Created += signalHandler;
                watcher.Changed += signalHandler;
                watcher.Renamed += renamedHandler;
                watcher.Error += delegate(object sender, ErrorEventArgs args)
                {
                    Exception watcherError = args.GetException();
                    string detail = watcherError == null ? "unknown watcher error" : watcherError.Message;
                    Log("Incoming job watcher reported an error; polling fallback remains active: " + detail, "WARN");
                    wakeEvent.Set();
                };

                watcher.EnableRaisingEvents = true;
                Log("Incoming and staging job watcher enabled for " + _paths.Root + "; polling fallback remains active.");
                return watcher;
            }
            catch (Exception ex)
            {
                Log("Incoming job watcher could not be enabled; using polling fallback only: " + ex.Message, "WARN");
                return null;
            }
        }

        private int GetWatchPollIntervalMilliseconds()
        {
            long seconds = Math.Max(1, _config.Processing.PollIntervalSeconds);
            long milliseconds = seconds * 1000L;
            return (int)Math.Min(milliseconds, int.MaxValue);
        }

        private bool IsIncomingJobReady(string jobDirectory)
        {
            try
            {
                string xpsPath = Directory.GetFiles(jobDirectory, "*.xps")
                    .Concat(Directory.GetFiles(jobDirectory, "*.oxps"))
                    .OrderBy(path => path, StringComparer.OrdinalIgnoreCase)
                    .FirstOrDefault();
                if (!string.IsNullOrWhiteSpace(xpsPath))
                {
                    if (!IsStableReadableFile(xpsPath))
                    {
                        return false;
                    }

                    string metadataPath = Path.Combine(jobDirectory, "metadata.json");
                    if (File.Exists(metadataPath))
                    {
                        return IsStableReadableFile(metadataPath);
                    }

                    int graceSeconds = Math.Max(0, _config.Processing.MetadataGraceSeconds);
                    return Directory.GetLastWriteTimeUtc(jobDirectory) <= DateTime.UtcNow.AddSeconds(-graceSeconds);
                }

                return Directory.GetLastWriteTimeUtc(jobDirectory) <= DateTime.UtcNow.AddSeconds(-2);
            }
            catch (DirectoryNotFoundException)
            {
                return false;
            }
            catch (IOException)
            {
                return false;
            }
        }

        private string GetRuntimeLockFileName()
        {
            if (_config.Processing.RequireJobOwnerMatch)
            {
                return "runtime-" + RuntimeUserUtilities.CurrentSafeUserKey + ".lock";
            }

            return "runtime.lock";
        }

        private static bool IsStableReadableFile(string path)
        {
            try
            {
                FileInfo info = new FileInfo(path);
                if (!info.Exists || info.Length <= 0)
                {
                    return false;
                }

                long initialLength = info.Length;
                using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    if (stream.Length != initialLength)
                    {
                        return false;
                    }
                }

                Thread.Sleep(250);
                info.Refresh();
                if (!info.Exists || info.Length != initialLength)
                {
                    return false;
                }

                using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    return stream.Length == initialLength;
                }
            }
            catch (IOException)
            {
                return false;
            }
            catch (UnauthorizedAccessException)
            {
                return false;
            }
        }

        // All work here stays on the local machine until OutlookMailer is
        // called. There is no direct HTTP, Graph, or raw SMTP send path in
        // this method.
    }
}
