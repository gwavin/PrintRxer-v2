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
    internal sealed class Program
    {
        [DllImport("kernel32.dll")]
        private static extern IntPtr GetConsoleWindow();

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("kernel32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool FreeConsole();

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern int SetCurrentProcessExplicitAppUserModelID(string appID);

        private const int SW_HIDE = 0;
        private const string AppUserModelId = "MN-CMS.HealthmailPrescription";
        private const string DisplayName = "MN-CMS Healthmail Prescription";
        private static bool _consoleDetached;

        [STAThread]
        private static int Main(string[] args)
        {
            try
            {
                TrySetAppUserModelId();
                string repoRoot = GetRepoRoot();
                string command = args.Length > 0 ? args[0].ToLowerInvariant() : "watch";
                bool showConsole = HasFlag(args, "--show-console");
                if (string.Equals(command, "watch", StringComparison.OrdinalIgnoreCase) && !showConsole)
                {
                    DetachConsoleWindow();
                }

                string configPath = GetOption(args, "--config");
                if (string.IsNullOrWhiteSpace(configPath))
                {
                    configPath = Path.Combine(repoRoot, "config", "printrxer.settings.json");
                }
                else
                {
                    configPath = ResolveAbsolutePath(repoRoot, configPath);
                }

                if (string.Equals(command, "self-test", StringComparison.OrdinalIgnoreCase))
                {
                    return RunSelfTest(repoRoot, configPath, GetOption(args, "--output"));
                }

                if (string.Equals(command, "validate-recipients", StringComparison.OrdinalIgnoreCase))
                {
                    return RunRecipientValidation(repoRoot, configPath, GetOption(args, "--output"), GetOption(args, "--max-age-days"));
                }

                AppConfig config = AppConfig.Load(configPath);
                AppRuntime runtime = new AppRuntime(repoRoot, configPath, config);

                switch (command)
                {
                    case "watch":
                        return runtime.Watch();
                    case "process-once":
                        return runtime.ProcessOnce();
                    case "generate-sample":
                        return runtime.GenerateSampleJob(GetRepeatedOptions(args, "--line"), GetOption(args, "--recipient"));
                    case "self-test":
                        return RunSelfTest(repoRoot, configPath, GetOption(args, "--output"));
                    case "validate-recipients":
                        return RunRecipientValidation(repoRoot, configPath, GetOption(args, "--output"), GetOption(args, "--max-age-days"));
                    default:
                        WriteConsoleLine("Unknown command: " + command, true);
                        return 1;
                }
            }
            catch (Exception ex)
            {
                WriteConsoleLine(ex.ToString(), true);
                return 1;
            }
        }

        private static void TrySetAppUserModelId()
        {
            try
            {
                SetCurrentProcessExplicitAppUserModelID(AppUserModelId);
            }
            catch
            {
            }
        }

        private static int RunSelfTest(string repoRoot, string configPath, string outputPath)
        {
            List<SelfTestCheckResult> checks = new List<SelfTestCheckResult>();
            List<string> lines = new List<string>();
            AppConfig config = null;
            WorkingPaths paths = null;

            AddSelfTestCheck(
                checks,
                "Configuration file",
                () =>
                {
                    if (!File.Exists(configPath))
                    {
                        throw new FileNotFoundException("Configuration file not found.", configPath);
                    }

                    return new SelfTestCheckResult
                    {
                        Status = SelfTestStatus.Passed,
                        Details = configPath
                    };
                });

            AddSelfTestCheck(
                checks,
                "Configuration parsing",
                () =>
                {
                    config = AppConfig.Load(configPath);
                    return new SelfTestCheckResult
                    {
                        Status = SelfTestStatus.Passed,
                        Details = "Configuration loaded successfully."
                    };
                });

            if (config != null)
            {
                AddSelfTestCheck(
                    checks,
                    "Working directories",
                    () =>
                    {
                        paths = WorkingPaths.Create(repoRoot, configPath, config);
                        paths.EnsureDirectories();
                        return new SelfTestCheckResult
                        {
                            Status = SelfTestStatus.Passed,
                            Details = paths.Root
                        };
                    });

                AddSelfTestCheck(
                    checks,
                    "Working directory security",
                    () =>
                    {
                        if (paths == null)
                        {
                            paths = WorkingPaths.Create(repoRoot, configPath, config);
                        }

                        PathSecurityUtilities.ValidateRuntimePaths(paths, config, configPath);
                        return new SelfTestCheckResult
                        {
                            Status = SelfTestStatus.Passed,
                            Details = "Protected working paths passed validation."
                        };
                    });

                AddSelfTestCheck(
                    checks,
                    "Direct send posture",
                    () =>
                    {
                        bool directSendAllowed = config.Mail != null && config.Mail.IsDirectSendAllowed();
                        string sendMode = config.Mail != null && !string.IsNullOrWhiteSpace(config.Mail.SendMode)
                            ? config.Mail.SendMode
                            : "Display";
                        return new SelfTestCheckResult
                        {
                            Status = SelfTestStatus.Passed,
                            Details = "SendMode=" + sendMode + "; AllowDirectSend=" + (directSendAllowed ? "true" : "false") + "; Outlook COM handoff only after curated recipient selection."
                        };
                    });

                AddSelfTestCheck(
                    checks,
                    "Processing limits",
                    () =>
                    {
                        return new SelfTestCheckResult
                        {
                            Status = SelfTestStatus.Passed,
                            Details =
                                "MaxInputBytes=" + config.Processing.MaxInputBytes.ToString(CultureInfo.InvariantCulture) +
                                "; MaxPageCount=" + config.Processing.MaxPageCount.ToString(CultureInfo.InvariantCulture) +
                                "; MaxRenderedPixelsPerPage=" + config.Processing.MaxRenderedPixelsPerPage.ToString(CultureInfo.InvariantCulture) +
                                "; JobPreparationTimeoutSeconds=" + config.Processing.JobPreparationTimeoutSeconds.ToString(CultureInfo.InvariantCulture) +
                                "; RenderTimeoutSeconds=" + config.Processing.RenderTimeoutSeconds.ToString(CultureInfo.InvariantCulture) +
                                "; MetadataGraceSeconds=" + config.Processing.MetadataGraceSeconds.ToString(CultureInfo.InvariantCulture) +
                                "; RequireJobOwnerMatch=" + config.Processing.RequireJobOwnerMatch.ToString(CultureInfo.InvariantCulture)
                        };
                    });

                AddSelfTestCheck(
                    checks,
                    "Logging limits",
                    () =>
                    {
                        return new SelfTestCheckResult
                        {
                            Status = SelfTestStatus.Passed,
                            Details =
                                "MaxLogBytes=" + config.Logging.MaxLogBytes.ToString(CultureInfo.InvariantCulture) +
                                "; MaxLogFiles=" + config.Logging.MaxLogFiles.ToString(CultureInfo.InvariantCulture)
                        };
                    });

                AddSelfTestCheck(
                    checks,
                    "Recipient data",
                    () =>
                    {
                        string warningMessage;
                        string selectedPath = RecipientRecord.InspectDataSource(configPath, config, out warningMessage);
                        List<RecipientRecord> recipients = RecipientRecord.Load(configPath, config, out warningMessage);
                        SelfTestStatus status = recipients.Count > 0 && string.IsNullOrWhiteSpace(warningMessage)
                            ? SelfTestStatus.Passed
                            : SelfTestStatus.Warning;
                        string details = selectedPath + " (" + recipients.Count.ToString(CultureInfo.InvariantCulture) + " recipients)";
                        if (!string.IsNullOrWhiteSpace(warningMessage))
                        {
                            details += " Warning: " + warningMessage;
                        }
                        else if (recipients.Count == 0)
                        {
                            details += " Warning: no active recipients were loaded.";
                        }

                        return new SelfTestCheckResult
                        {
                            Status = status,
                            Details = details
                        };
                    });

                AddSelfTestCheck(checks, "Print Spooler", GetSpoolerSelfTestResult);
                AddSelfTestCheck(checks, "printRxer printer queue", () => GetPrinterSelfTestResult(config));
                AddSelfTestCheck(
                    checks,
                    "Outlook COM registration",
                    () =>
                    {
                        string executablePath = OutlookMailer.GetRegistrationSelfTestPath();
                        return new SelfTestCheckResult
                        {
                            Status = SelfTestStatus.Passed,
                            Details = executablePath
                        };
                    });
                AddSelfTestCheck(
                    checks,
                    "Outlook COM activation",
                    () =>
                    {
                        string details = OutlookMailer.RunActivationSelfTest();
                        return new SelfTestCheckResult
                        {
                            Status = SelfTestStatus.Passed,
                            Details = details
                        };
                    });
                if (!string.IsNullOrWhiteSpace(config.Mail.SendUsingAccountSmtp))
                {
                    AddSelfTestCheck(
                        checks,
                        "Configured Outlook send account",
                        () =>
                        {
                            string details = OutlookMailer.RunSendAccountSelfTest(config.Mail.SendUsingAccountSmtp);
                            return new SelfTestCheckResult
                            {
                                Status = SelfTestStatus.Passed,
                                Details = details
                            };
                        });
                }
            }

            lines.Add(DisplayName + " self-test");
            lines.Add("Configuration: " + configPath);
            lines.Add(string.Empty);

            int passedCount = 0;
            int warningCount = 0;
            int failedCount = 0;
            foreach (SelfTestCheckResult check in checks)
            {
                string label;
                switch (check.Status)
                {
                    case SelfTestStatus.Warning:
                        label = "WARN";
                        warningCount++;
                        break;
                    case SelfTestStatus.Failed:
                        label = "FAIL";
                        failedCount++;
                        break;
                    default:
                        label = "PASS";
                        passedCount++;
                        break;
                }

                string line = string.Format(
                    CultureInfo.InvariantCulture,
                    "[{0}] {1}: {2}",
                    label,
                    check.Name ?? string.Empty,
                    string.IsNullOrWhiteSpace(check.Details) ? "OK" : check.Details);
                lines.Add(line);
            }

            lines.Add(string.Empty);
            lines.Add(
                string.Format(
                    CultureInfo.InvariantCulture,
                    "Summary: {0} passed, {1} warnings, {2} failed.",
                    passedCount,
                    warningCount,
                    failedCount));

            foreach (string line in lines)
            {
                bool isFailureLine = line.StartsWith("[FAIL]", StringComparison.OrdinalIgnoreCase) || line.StartsWith("Summary:", StringComparison.OrdinalIgnoreCase) && failedCount > 0;
                WriteConsoleLine(line, isFailureLine);
            }

            if (!string.IsNullOrWhiteSpace(outputPath))
            {
                string resolvedOutputPath = ResolveAbsolutePath(repoRoot, outputPath);
                string directory = Path.GetDirectoryName(resolvedOutputPath);
                if (!string.IsNullOrWhiteSpace(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                File.WriteAllLines(resolvedOutputPath, lines.ToArray(), Encoding.UTF8);
            }

            return failedCount > 0 ? 1 : 0;
        }

        private static int RunRecipientValidation(string repoRoot, string configPath, string outputPath, string maxAgeDaysOption)
        {
            int maxAgeDays = 30;
            int parsedMaxAgeDays;
            if (!string.IsNullOrWhiteSpace(maxAgeDaysOption)
                && int.TryParse(maxAgeDaysOption, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsedMaxAgeDays)
                && parsedMaxAgeDays >= 0)
            {
                maxAgeDays = parsedMaxAgeDays;
            }

            AppConfig config = AppConfig.Load(configPath);
            RecipientValidationReport report = RecipientRecord.Validate(configPath, config, maxAgeDays);
            List<string> lines = new List<string>();
            lines.Add(DisplayName + " recipient validation");
            lines.Add("Configuration: " + configPath);
            lines.Add("Recipient source: " + report.SelectedPath);
            lines.Add("Active recipients: " + report.ActiveRecipientCount.ToString(CultureInfo.InvariantCulture));
            lines.Add("Inactive rows skipped: " + report.InactiveRowCount.ToString(CultureInfo.InvariantCulture));
            lines.Add(string.Empty);

            foreach (RecipientValidationIssue issue in report.Issues ?? new List<RecipientValidationIssue>())
            {
                lines.Add(
                    string.Format(
                        CultureInfo.InvariantCulture,
                        "[{0}] {1}: {2}",
                        string.IsNullOrWhiteSpace(issue.Severity) ? "INFO" : issue.Severity.ToUpperInvariant(),
                        issue.Code ?? "Issue",
                        issue.Details ?? string.Empty));
            }

            lines.Add(string.Empty);
            lines.Add(
                string.Format(
                    CultureInfo.InvariantCulture,
                    "Summary: {0} errors, {1} warnings, {2} infos.",
                    report.ErrorCount,
                    report.WarningCount,
                    report.InfoCount));

            foreach (string line in lines)
            {
                bool isFailureLine =
                    line.StartsWith("[ERROR]", StringComparison.OrdinalIgnoreCase) ||
                    (line.StartsWith("Summary:", StringComparison.OrdinalIgnoreCase) && report.ErrorCount > 0);
                WriteConsoleLine(line, isFailureLine);
            }

            if (!string.IsNullOrWhiteSpace(outputPath))
            {
                string resolvedOutputPath = ResolveAbsolutePath(repoRoot, outputPath);
                string directory = Path.GetDirectoryName(resolvedOutputPath);
                if (!string.IsNullOrWhiteSpace(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                File.WriteAllLines(resolvedOutputPath, lines.ToArray(), Encoding.UTF8);
            }

            return report.ErrorCount > 0 ? 1 : 0;
        }

        private static void AddSelfTestCheck(List<SelfTestCheckResult> checks, string name, Func<SelfTestCheckResult> evaluator)
        {
            try
            {
                SelfTestCheckResult result = evaluator();
                result = result ?? new SelfTestCheckResult();
                result.Name = name;
                if (string.IsNullOrWhiteSpace(result.Details))
                {
                    result.Details = "OK";
                }

                checks.Add(result);
            }
            catch (Exception ex)
            {
                checks.Add(
                    new SelfTestCheckResult
                    {
                        Name = name,
                        Status = SelfTestStatus.Failed,
                        Details = ex.Message
                    });
            }
        }

        private static SelfTestCheckResult GetSpoolerSelfTestResult()
        {
            using (ServiceController spooler = new ServiceController("Spooler"))
            {
                spooler.Refresh();
                return new SelfTestCheckResult
                {
                    Status = spooler.Status == ServiceControllerStatus.Running ? SelfTestStatus.Passed : SelfTestStatus.Failed,
                    Details = "Status: " + spooler.Status.ToString()
                };
            }
        }

        private static SelfTestCheckResult GetPrinterSelfTestResult(AppConfig config)
        {
            using (ServiceController spooler = new ServiceController("Spooler"))
            {
                spooler.Refresh();
                if (spooler.Status != ServiceControllerStatus.Running)
                {
                    throw new InvalidOperationException("The Print Spooler is not running.");
                }
            }

            using (System.Printing.LocalPrintServer printServer = new System.Printing.LocalPrintServer())
            {
                System.Printing.PrintQueue queue = printServer.GetPrintQueues(new[]
                {
                    System.Printing.EnumeratedPrintQueueTypes.Local,
                    System.Printing.EnumeratedPrintQueueTypes.Connections
                })
                .FirstOrDefault(candidate => string.Equals(candidate.Name, config.Printer.Name, StringComparison.OrdinalIgnoreCase));

                if (queue == null)
                {
                    throw new InvalidOperationException("Printer queue '" + config.Printer.Name + "' was not found.");
                }

                queue.Refresh();
                string driverName = queue.QueueDriver != null ? queue.QueueDriver.Name : string.Empty;
                string portName = queue.QueuePort != null ? queue.QueuePort.Name : string.Empty;
                List<string> details = new List<string>();
                details.Add("Driver: " + driverName);
                details.Add("Port: " + portName);
                details.Add("Status: " + queue.QueueStatus.ToString());

                bool driverMatches = string.IsNullOrWhiteSpace(config.Printer.DriverName)
                    || string.Equals(driverName, config.Printer.DriverName, StringComparison.OrdinalIgnoreCase);
                bool portMatches = string.IsNullOrWhiteSpace(config.Printer.PortName)
                    || string.Equals(portName, config.Printer.PortName, StringComparison.OrdinalIgnoreCase);

                return new SelfTestCheckResult
                {
                    Status = driverMatches && portMatches ? SelfTestStatus.Passed : SelfTestStatus.Warning,
                    Details = string.Join("; ", details)
                };
            }
        }

        private static void DetachConsoleWindow()
        {
            if (_consoleDetached)
            {
                return;
            }

            IntPtr handle = GetConsoleWindow();
            if (handle != IntPtr.Zero)
            {
                ShowWindow(handle, SW_HIDE);
                FreeConsole();
            }

            _consoleDetached = true;
        }

        private static void WriteConsoleLine(string value, bool isError)
        {
            if (_consoleDetached)
            {
                return;
            }

            try
            {
                if (isError)
                {
                    Console.Error.WriteLine(value);
                }
                else
                {
                    Console.WriteLine(value);
                }
            }
            catch (IOException)
            {
            }
            catch (InvalidOperationException)
            {
            }
        }

        private static string GetRepoRoot()
        {
            string current = Path.GetFullPath(AppDomain.CurrentDomain.BaseDirectory);
            while (!string.IsNullOrWhiteSpace(current))
            {
                bool looksLikeRepoRoot =
                    Directory.Exists(Path.Combine(current, "agent")) &&
                    Directory.Exists(Path.Combine(current, "tools")) &&
                    File.Exists(Path.Combine(current, "config", "printrxer.settings.sample.json"));
                if (looksLikeRepoRoot)
                {
                    return current;
                }

                DirectoryInfo parent = Directory.GetParent(current);
                if (parent == null)
                {
                    break;
                }

                current = parent.FullName;
            }

            return Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ".."));
        }

        private static string GetOption(string[] args, string name)
        {
            for (int i = 0; i < args.Length - 1; i++)
            {
                if (string.Equals(args[i], name, StringComparison.OrdinalIgnoreCase))
                {
                    return args[i + 1];
                }
            }

            return null;
        }

        private static bool HasFlag(string[] args, string name)
        {
            for (int i = 0; i < args.Length; i++)
            {
                if (string.Equals(args[i], name, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }

        private static List<string> GetRepeatedOptions(string[] args, string name)
        {
            List<string> values = new List<string>();

            for (int i = 0; i < args.Length - 1; i++)
            {
                if (string.Equals(args[i], name, StringComparison.OrdinalIgnoreCase))
                {
                    values.Add(args[i + 1]);
                }
            }

            return values;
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

    // AppRuntime owns the local workstation pipeline: pick up a captured XPS
    // job, process it on disk, and only then hand the result to Outlook.
}
