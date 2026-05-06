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
    [DataContract]
    internal sealed class AppConfig
    {
        [DataMember]
        public PrinterSettings Printer { get; set; }

        [DataMember]
        public PathSettings Paths { get; set; }

        [DataMember]
        public RecipientSettings Recipients { get; set; }

        [DataMember]
        public MailSettings Mail { get; set; }

        [DataMember]
        public RenderingSettings Rendering { get; set; }

        [DataMember]
        public ProcessingSettings Processing { get; set; }

        [DataMember]
        public LoggingSettings Logging { get; set; }

        public static AppConfig Load(string path)
        {
            if (!File.Exists(path))
            {
                throw new FileNotFoundException("Configuration file not found.", path);
            }

            AppConfig config = JsonUtilities.DeserializeFromFile<AppConfig>(path);
            if (config == null)
            {
                throw new InvalidOperationException("Configuration file could not be parsed.");
            }

            if (config.Printer == null) config.Printer = new PrinterSettings();
            if (config.Paths == null) config.Paths = new PathSettings();
            if (config.Recipients == null) config.Recipients = new RecipientSettings();
            if (config.Mail == null) config.Mail = new MailSettings();
            if (config.Rendering == null) config.Rendering = new RenderingSettings();
            if (config.Processing == null) config.Processing = new ProcessingSettings();
            if (config.Logging == null) config.Logging = new LoggingSettings();

            if (config.Recipients.MinimumAliasLength <= 0) config.Recipients.MinimumAliasLength = 4;
            if (string.IsNullOrWhiteSpace(config.Recipients.PreferredFilePrefix)) config.Recipients.PreferredFilePrefix = "HM Recipients List";
            if (config.Rendering.Dpi <= 0) config.Rendering.Dpi = 150;
            if (config.Rendering.JpegQuality <= 0) config.Rendering.JpegQuality = 85;
            if (config.Processing.PollIntervalSeconds <= 0) config.Processing.PollIntervalSeconds = 5;
            if (config.Processing.PickerInactivityTimeoutSeconds <= 0) config.Processing.PickerInactivityTimeoutSeconds = 180;
            if (config.Processing.MinimumFreeDiskBytes <= 0) config.Processing.MinimumFreeDiskBytes = 256L * 1024L * 1024L;
            if (config.Processing.ArchiveRetentionDays < 0) config.Processing.ArchiveRetentionDays = 0;
            if (config.Processing.MaxInputBytes <= 0) config.Processing.MaxInputBytes = 100L * 1024L * 1024L;
            if (config.Processing.MaxPageCount <= 0) config.Processing.MaxPageCount = 250;
            if (config.Processing.MaxRenderedPixelsPerPage <= 0) config.Processing.MaxRenderedPixelsPerPage = 50000000L;
            if (config.Processing.JobPreparationTimeoutSeconds <= 0) config.Processing.JobPreparationTimeoutSeconds = 180;
            if (config.Processing.RenderTimeoutSeconds <= 0) config.Processing.RenderTimeoutSeconds = 180;
            if (config.Processing.MetadataGraceSeconds < 0) config.Processing.MetadataGraceSeconds = 10;
            if (config.Logging.MaxLogBytes <= 0) config.Logging.MaxLogBytes = 10L * 1024L * 1024L;
            if (config.Logging.MaxLogFiles < 0) config.Logging.MaxLogFiles = 0;
            else if (config.Logging.MaxLogFiles == 0) config.Logging.MaxLogFiles = 5;
            if (!config.Mail.AllowDirectSend.HasValue) config.Mail.AllowDirectSend = false;
            config.Mail.SendMode = MailSettings.NormalizeReviewMode(config.Mail.SendMode);
            if (string.IsNullOrWhiteSpace(config.Mail.UnmatchedMode)) config.Mail.UnmatchedMode = "Display";

            return config;
        }
    }

    [DataContract]
    internal sealed class PrinterSettings
    {
        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public string DriverName { get; set; }

        [DataMember]
        public string PortName { get; set; }
    }

    [DataContract]
    internal sealed class PathSettings
    {
        [DataMember]
        public string WorkingRoot { get; set; }

        [DataMember]
        public string RecipientsCsvPath { get; set; }
    }

    [DataContract]
    internal sealed class RecipientSettings
    {
        [DataMember]
        public string NameColumn { get; set; }

        [DataMember]
        public string EmailColumn { get; set; }

        [DataMember]
        public string MatchTermsColumn { get; set; }

        [DataMember]
        public string ActiveColumn { get; set; }

        [DataMember]
        public string AliasSeparator { get; set; }

        [DataMember]
        public string PreferredFilePrefix { get; set; }

        [DataMember]
        public int MinimumAliasLength { get; set; }
    }

    [DataContract]
    internal sealed class MailSettings
    {
        [DataMember]
        public string SendMode { get; set; }

        [DataMember]
        public string UnmatchedMode { get; set; }

        [DataMember]
        public bool? AllowDirectSend { get; set; }

        [DataMember]
        public string RecipientOverride { get; set; }

        [DataMember]
        public string Cc { get; set; }

        [DataMember]
        public string Bcc { get; set; }

        [DataMember]
        public string SubjectTemplate { get; set; }

        [DataMember]
        public string BodyTemplate { get; set; }

        [DataMember]
        public string AttachmentNameTemplate { get; set; }

        [DataMember]
        public string CustomMessage { get; set; }

        [DataMember]
        public string SendUsingAccountSmtp { get; set; }

        public bool IsDirectSendAllowed()
        {
            return AllowDirectSend.HasValue && AllowDirectSend.Value;
        }

        public static string NormalizeReviewMode(string value)
        {
            if (string.Equals(value, "Send", StringComparison.OrdinalIgnoreCase))
            {
                return "Send";
            }

            if (string.Equals(value, "SaveDraft", StringComparison.OrdinalIgnoreCase))
            {
                return "SaveDraft";
            }

            return "Display";
        }
    }

    [DataContract]
    internal sealed class RenderingSettings
    {
        [DataMember]
        public int Dpi { get; set; }

        [DataMember]
        public int JpegQuality { get; set; }
    }

    [DataContract]
    internal sealed class ProcessingSettings
    {
        [DataMember]
        public int PollIntervalSeconds { get; set; }

        [DataMember]
        public int PickerInactivityTimeoutSeconds { get; set; }

        [DataMember]
        public int ArchiveRetentionDays { get; set; }

        [DataMember]
        public long MinimumFreeDiskBytes { get; set; }

        [DataMember]
        public long MaxInputBytes { get; set; }

        [DataMember]
        public int MaxPageCount { get; set; }

        [DataMember]
        public long MaxRenderedPixelsPerPage { get; set; }

        [DataMember]
        public int JobPreparationTimeoutSeconds { get; set; }

        [DataMember]
        public int RenderTimeoutSeconds { get; set; }

        [DataMember]
        public int MetadataGraceSeconds { get; set; }

        [DataMember]
        public bool RequireJobOwnerMatch { get; set; }
    }

    [DataContract]
    internal sealed class LoggingSettings
    {
        [DataMember]
        public bool VerboseConsole { get; set; }

        [DataMember]
        public long MaxLogBytes { get; set; }

        [DataMember]
        public int MaxLogFiles { get; set; }
    }

    // The working root is the local on-disk audit trail for captured,
    // processing, and archived jobs.
    internal sealed class WorkingPaths
    {
        public string Root { get; private set; }
        public string Spool { get; private set; }
        public string Incoming { get; private set; }
        public string Processing { get; private set; }
        public string Archive { get; private set; }
        public string Drafts { get; private set; }
        public string Sent { get; private set; }
        public string Unmatched { get; private set; }
        public string Failed { get; private set; }
        public string Logs { get; private set; }
        public string LogFile { get; private set; }

        public static WorkingPaths Create(string repoRoot, string configPath, AppConfig config)
        {
            string configDirectory = Path.GetDirectoryName(configPath);
            string workingRoot = ResolveAbsolutePath(configDirectory, config.Paths.WorkingRoot);

            WorkingPaths paths = new WorkingPaths();
            paths.Root = workingRoot;
            paths.Spool = Path.Combine(workingRoot, "spool");
            paths.Incoming = Path.Combine(workingRoot, "incoming");
            paths.Processing = Path.Combine(workingRoot, "processing");
            paths.Archive = Path.Combine(workingRoot, "archive");
            paths.Drafts = Path.Combine(paths.Archive, "drafts");
            paths.Sent = Path.Combine(paths.Archive, "sent");
            paths.Unmatched = Path.Combine(paths.Archive, "unmatched");
            paths.Failed = Path.Combine(paths.Archive, "failed");
            paths.Logs = Path.Combine(workingRoot, "logs");
            paths.LogFile = Path.Combine(paths.Logs, "printrxer-agent.log");
            return paths;
        }

        public void EnsureDirectories()
        {
            Directory.CreateDirectory(Root);
            Directory.CreateDirectory(Spool);
            Directory.CreateDirectory(Incoming);
            Directory.CreateDirectory(Processing);
            Directory.CreateDirectory(Archive);
            Directory.CreateDirectory(Drafts);
            Directory.CreateDirectory(Sent);
            Directory.CreateDirectory(Unmatched);
            Directory.CreateDirectory(Failed);
            Directory.CreateDirectory(Logs);
        }

        private static string ResolveAbsolutePath(string basePath, string path)
        {
            string expanded = Environment.ExpandEnvironmentVariables(path);
            if (Path.IsPathRooted(expanded))
            {
                return Path.GetFullPath(expanded);
            }

            return Path.GetFullPath(Path.Combine(basePath, expanded));
        }
    }

}
