using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;
using System.Windows.Forms;

[assembly: AssemblyTitle("MN-CMS Healthmail Prescription Installer")]
[assembly: AssemblyDescription("Installer for the MN-CMS Healthmail Prescription workflow")]
[assembly: AssemblyCompany("MN-CMS")]
[assembly: AssemblyProduct("MN-CMS Healthmail Prescription")]
[assembly: AssemblyCopyright("Copyright (c) MN-CMS Healthmail Prescription contributors")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]

namespace PrintRxer.Installer
{
    internal sealed class InstallerOptions
    {
        public InstallerOptions()
        {
            RegisterScheduledTask = true;
            InstallMode = "AgentOnly";
            SetAsDefault = false;
            KeepExtractedFiles = true;
        }

        public bool RegisterScheduledTask { get; private set; }
        public string InstallMode { get; private set; }
        public bool SetAsDefault { get; private set; }
        public bool PerUserInteractiveAgent { get; private set; }
        public string RecipientOverride { get; private set; }
        public string SendMode { get; private set; }
        public string SendUsingAccountSmtp { get; private set; }
        public string RuntimeUser { get; private set; }
        public string ConfigTemplate { get; private set; }
        public string ExtractOnlyDirectory { get; private set; }
        public bool OverwriteExtractDirectory { get; private set; }
        public bool KeepExtractedFiles { get; private set; }
        public bool Uninstall { get; private set; }
        public bool RemoveData { get; private set; }
        public bool KeepLogs { get; private set; }
        public bool KeepRecipients { get; private set; }
        public bool RemoveRecipients { get; private set; }
        public bool PlanOnly { get; private set; }
        public bool Quiet { get; private set; }
        public bool ShowHelp { get; private set; }

        public static InstallerOptions Parse(string[] args)
        {
            InstallerOptions options = new InstallerOptions();
            string[] effectiveArgs = args ?? new string[0];
            for (int i = 0; i < effectiveArgs.Length; i++)
            {
                string argument = effectiveArgs[i] ?? string.Empty;
                switch (argument.Trim())
                {
                    case "--no-task":
                        options.RegisterScheduledTask = false;
                        break;
                    case "--no-default-printer":
                        options.SetAsDefault = false;
                        break;
                    case "--agent-only":
                        options.InstallMode = "AgentOnly";
                        break;
                    case "--custom-print-stack":
                        options.InstallMode = "CustomPrintStack";
                        break;
                    case "--set-default-printer":
                        options.SetAsDefault = true;
                        break;
                    case "--per-user-agent":
                        options.PerUserInteractiveAgent = true;
                        break;
                    case "--recipient-override":
                        options.RecipientOverride = ReadValue(effectiveArgs, ref i, argument);
                        break;
                    case "--send-mode":
                        options.SendMode = ReadValue(effectiveArgs, ref i, argument);
                        break;
                    case "--send-account":
                        options.SendUsingAccountSmtp = ReadValue(effectiveArgs, ref i, argument);
                        break;
                    case "--runtime-user":
                        options.RuntimeUser = ReadValue(effectiveArgs, ref i, argument);
                        break;
                    case "--config-template":
                        options.ConfigTemplate = ReadValue(effectiveArgs, ref i, argument);
                        break;
                    case "--extract-only":
                        options.ExtractOnlyDirectory = ReadValue(effectiveArgs, ref i, argument);
                        break;
                    case "--overwrite":
                        options.OverwriteExtractDirectory = true;
                        break;
                    case "--keep-files":
                        options.KeepExtractedFiles = true;
                        break;
                    case "--uninstall":
                        options.Uninstall = true;
                        break;
                    case "--remove-data":
                        options.RemoveData = true;
                        break;
                    case "--keep-logs":
                        options.KeepLogs = true;
                        break;
                    case "--keep-recipients":
                        options.KeepRecipients = true;
                        break;
                    case "--remove-recipients":
                        options.RemoveRecipients = true;
                        break;
                    case "--plan-only":
                        options.PlanOnly = true;
                        break;
                    case "--quiet":
                        options.Quiet = true;
                        break;
                    case "--help":
                    case "/?":
                    case "-?":
                        options.ShowHelp = true;
                        break;
                    default:
                        throw new ArgumentException("Unknown option: " + argument);
                }
            }

            if (options.SetAsDefault && !string.Equals(options.InstallMode, "CustomPrintStack", StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException("--set-default-printer requires --custom-print-stack.");
            }

            if (!string.IsNullOrWhiteSpace(options.SendMode))
            {
                string normalizedSendMode = options.SendMode.Trim();
                if (!string.Equals(normalizedSendMode, "SaveDraft", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(normalizedSendMode, "Display", StringComparison.OrdinalIgnoreCase))
                {
                    throw new ArgumentException("Unsupported send mode: " + options.SendMode);
                }

                options.SendMode = normalizedSendMode;
            }

            if (!string.IsNullOrWhiteSpace(options.ConfigTemplate))
            {
                string normalizedConfigTemplate = options.ConfigTemplate.Trim();
                if (!string.Equals(normalizedConfigTemplate, "Standard", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(normalizedConfigTemplate, "Production", StringComparison.OrdinalIgnoreCase))
                {
                    throw new ArgumentException("Unsupported config template: " + options.ConfigTemplate);
                }

                options.ConfigTemplate = normalizedConfigTemplate;
            }

            if (!options.Uninstall && (options.RemoveData || options.KeepLogs || options.KeepRecipients || options.RemoveRecipients || options.PlanOnly))
            {
                throw new ArgumentException("--remove-data, --keep-logs, --keep-recipients, --remove-recipients, and --plan-only require --uninstall.");
            }

            if (options.RemoveRecipients && !options.RemoveData)
            {
                throw new ArgumentException("--remove-recipients requires --remove-data.");
            }

            return options;
        }

        public string BuildInstallPowerShellArguments(string installScriptPath)
        {
            List<string> arguments = new List<string>
            {
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                QuoteForCommandLine(installScriptPath),
                "-UsePrebuiltArtifacts"
            };

            arguments.Add(RegisterScheduledTask ? "-RegisterScheduledTask" : "-RegisterScheduledTask:$false");
            arguments.Add("-InstallMode");
            arguments.Add(InstallMode);
            if (SetAsDefault)
            {
                arguments.Add("-SetAsDefault");
            }

            if (PerUserInteractiveAgent)
            {
                arguments.Add("-PerUserInteractiveAgent");
            }

            if (!string.IsNullOrWhiteSpace(RecipientOverride))
            {
                arguments.Add("-RecipientOverride");
                arguments.Add(QuoteForCommandLine(RecipientOverride));
            }

            if (!string.IsNullOrWhiteSpace(SendMode))
            {
                arguments.Add("-SendMode");
                arguments.Add(QuoteForCommandLine(SendMode));
            }

            if (!string.IsNullOrWhiteSpace(SendUsingAccountSmtp))
            {
                arguments.Add("-SendUsingAccountSmtp");
                arguments.Add(QuoteForCommandLine(SendUsingAccountSmtp));
            }

            if (!string.IsNullOrWhiteSpace(RuntimeUser))
            {
                arguments.Add("-RuntimeUser");
                arguments.Add(QuoteForCommandLine(RuntimeUser));
            }

            if (!string.IsNullOrWhiteSpace(ConfigTemplate))
            {
                arguments.Add("-ConfigTemplate");
                arguments.Add(QuoteForCommandLine(ConfigTemplate));
            }

            return string.Join(" ", arguments);
        }

        public string BuildUninstallPowerShellArguments(string uninstallScriptPath)
        {
            List<string> arguments = new List<string>
            {
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                QuoteForCommandLine(uninstallScriptPath)
            };

            if (!string.IsNullOrWhiteSpace(ConfigTemplate))
            {
                // ConfigTemplate is accepted for install only. Do not pass it
                // to uninstall, but allow wrappers that reuse a common option
                // set to call --uninstall safely.
            }

            if (!string.IsNullOrWhiteSpace(RuntimeUser))
            {
                // RuntimeUser is also install-only. Uninstall removes the
                // machine-wide task/print components by their stable names.
            }

            if (RemoveData)
            {
                arguments.Add("-RemoveData");
            }

            if (KeepLogs)
            {
                arguments.Add("-KeepLogs");
            }

            if (KeepRecipients)
            {
                arguments.Add("-KeepRecipients");
            }

            if (RemoveRecipients)
            {
                arguments.Add("-RemoveRecipients");
            }

            if (PlanOnly)
            {
                arguments.Add("-PlanOnly");
            }

            return string.Join(" ", arguments);
        }

        public static string BuildUsageText()
        {
            StringBuilder builder = new StringBuilder();
            builder.AppendLine("printRxer Installer");
            builder.AppendLine();
            builder.AppendLine("Options:");
            builder.AppendLine("  --recipient-override <email>   Force outbound mail to one address.");
            builder.AppendLine("  --send-mode <SaveDraft|Display>");
            builder.AppendLine("  --send-account <smtp>          Pick the Outlook sending account.");
            builder.AppendLine("  --runtime-user <user>          Install for a specific runtime Windows user.");
            builder.AppendLine("  --config-template <Standard|Production>");
            builder.AppendLine("  --agent-only                   Install managed agent only. This is the default.");
            builder.AppendLine("  --custom-print-stack           Also install native monitor, driver, port, and queue.");
            builder.AppendLine("  --set-default-printer          Set printRxer as the default printer; requires --custom-print-stack.");
            builder.AppendLine("  --per-user-agent               Register an all-users interactive logon agent and require job owner matching.");
            builder.AppendLine("  --no-default-printer           Compatibility option; default-printer changes are opt-in.");
            builder.AppendLine("  --no-task                      Do not register the logon worker task.");
            builder.AppendLine("  --extract-only <folder>        Extract the embedded bundle without installing.");
            builder.AppendLine("  --overwrite                    Allow an existing extract-only folder to be replaced.");
            builder.AppendLine("  --keep-files                   Keep extracted installer files after a normal install. This is the default.");
            builder.AppendLine("  --uninstall                    Run the bundled uninstall script instead of installing.");
            builder.AppendLine("  --plan-only                    With --uninstall, report what would be removed without changing the machine.");
            builder.AppendLine("  --remove-data                  With --uninstall, remove local working data.");
            builder.AppendLine("  --keep-logs                    With --uninstall --remove-data, keep logs.");
            builder.AppendLine("  --keep-recipients              With --uninstall --remove-data, compatibility option; recipients are kept by default.");
            builder.AppendLine("  --remove-recipients            With --uninstall --remove-data, remove recipient data.");
            builder.AppendLine("  --quiet                        Suppress success/cancel message boxes.");
            builder.AppendLine("  --help                         Show this help.");
            return builder.ToString();
        }

        private static string ReadValue(string[] args, ref int index, string optionName)
        {
            if (args == null || index + 1 >= args.Length || string.IsNullOrWhiteSpace(args[index + 1]))
            {
                throw new ArgumentException("Missing value for " + optionName);
            }

            index++;
            return args[index];
        }

        private static string QuoteForCommandLine(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return "\"\"";
            }

            bool needsQuotes = value.IndexOfAny(new[] { ' ', '\t', '\n', '\r', '"' }) >= 0;
            if (!needsQuotes)
            {
                return value;
            }

            StringBuilder builder = new StringBuilder();
            builder.Append('"');
            int backslashCount = 0;
            foreach (char character in value)
            {
                if (character == '\\')
                {
                    backslashCount++;
                    continue;
                }

                if (character == '"')
                {
                    builder.Append('\\', backslashCount * 2 + 1);
                    builder.Append('"');
                    backslashCount = 0;
                    continue;
                }

                if (backslashCount > 0)
                {
                    builder.Append('\\', backslashCount);
                    backslashCount = 0;
                }

                builder.Append(character);
            }

            if (backslashCount > 0)
            {
                builder.Append('\\', backslashCount * 2);
            }

            builder.Append('"');
            return builder.ToString();
        }
    }

    internal static class Program
    {
        private const string BundleResourceName = "PrintRxer.Bundle.zip";
        private const int InstallerEntropyBytes = 16;

        [STAThread]
        private static int Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string workingDirectory = null;
            try
            {
                InstallerOptions options = InstallerOptions.Parse(args);
                if (options.ShowHelp)
                {
                    ShowInfo(InstallerOptions.BuildUsageText(), "printRxer Installer");
                    return 0;
                }

                if (RequiresElevation(options) && !IsProcessElevated())
                {
                    return RelaunchSelfElevated(args);
                }

                workingDirectory = ResolveWorkingDirectory(options);
                ExtractBundleTo(workingDirectory, options.OverwriteExtractDirectory);

                if (!string.IsNullOrWhiteSpace(options.ExtractOnlyDirectory))
                {
                    return 0;
                }

                string scriptPath = options.Uninstall
                    ? Path.Combine(workingDirectory, "tools", "Uninstall-PrintRxer.ps1")
                    : Path.Combine(workingDirectory, "tools", "Install-PrintRxer.ps1");
                if (!File.Exists(scriptPath))
                {
                    throw new FileNotFoundException("Setup script was not found after extraction.", scriptPath);
                }

                ProcessStartInfo startInfo = new ProcessStartInfo
                {
                    FileName = GetWindowsPowerShellPath(),
                    Arguments = options.Uninstall
                        ? options.BuildUninstallPowerShellArguments(scriptPath)
                        : options.BuildInstallPowerShellArguments(scriptPath),
                    WorkingDirectory = workingDirectory,
                    UseShellExecute = false
                };

                using (Process process = Process.Start(startInfo))
                {
                    if (process == null)
                    {
                        throw new InvalidOperationException("The installer process could not be started.");
                    }

                    process.WaitForExit();
                    if (process.ExitCode != 0)
                    {
                        string operationName = options.Uninstall ? "uninstall" : "setup";
                        ShowError("printRxer " + operationName + " did not complete successfully." + Environment.NewLine + Environment.NewLine +
                                  "Working folder: " + workingDirectory + Environment.NewLine +
                                  "Exit code: " + process.ExitCode, "printRxer Installer");
                    }
                    else if (!options.Quiet)
                    {
                        string completionMessage = options.Uninstall
                            ? "printRxer uninstall completed."
                            : string.Equals(options.InstallMode, "CustomPrintStack", StringComparison.OrdinalIgnoreCase)
                            ? "printRxer installation completed." + Environment.NewLine + Environment.NewLine + "You can now print to the printRxer queue on this computer."
                            : "printRxer agent-only installation completed." + Environment.NewLine + Environment.NewLine + "The custom printer queue was not installed. Use --custom-print-stack only after that machine-wide print stack has been approved.";
                        ShowInfo(completionMessage, "printRxer Installer");
                    }

                    return process.ExitCode;
                }
            }
            catch (Win32Exception ex)
            {
                if (ex.NativeErrorCode == 1223)
                {
                    if (!ContainsQuiet(args))
                    {
                        ShowInfo("The installation was cancelled before admin approval was granted.", "printRxer Installer");
                    }

                    return 1223;
                }

                ShowError(ex.Message, "printRxer Installer");
                return 1;
            }
            catch (Exception ex)
            {
                ShowError(ex.Message + Environment.NewLine + Environment.NewLine +
                          "If you need the full bundle, rerun the installer with --extract-only <folder>.",
                    "printRxer Installer");
                return 1;
            }
            finally
            {
                if (ShouldDeleteWorkingDirectory(args, workingDirectory))
                {
                    TryDeleteDirectory(workingDirectory);
                }
            }
        }

        private static string ResolveWorkingDirectory(InstallerOptions options)
        {
            if (!string.IsNullOrWhiteSpace(options.ExtractOnlyDirectory))
            {
                return Path.GetFullPath(options.ExtractOnlyDirectory);
            }

            if (options != null && options.Uninstall && options.PlanOnly)
            {
                return CreateUserWorkingDirectory();
            }

            return CreateSecureWorkingDirectory();
        }

        private static bool RequiresElevation(InstallerOptions options)
        {
            if (options == null || !string.IsNullOrWhiteSpace(options.ExtractOnlyDirectory))
            {
                return false;
            }

            return !(options.Uninstall && options.PlanOnly);
        }

        private static bool IsProcessElevated()
        {
            using (WindowsIdentity identity = WindowsIdentity.GetCurrent())
            {
                WindowsPrincipal principal = new WindowsPrincipal(identity);
                return principal.IsInRole(WindowsBuiltInRole.Administrator);
            }
        }

        private static int RelaunchSelfElevated(string[] args)
        {
            string executablePath = Assembly.GetExecutingAssembly().Location;
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = executablePath,
                Arguments = BuildProcessArguments(args),
                UseShellExecute = true,
                Verb = "runas"
            };

            using (Process process = Process.Start(startInfo))
            {
                if (process == null)
                {
                    throw new InvalidOperationException("The elevated installer process could not be started.");
                }

                process.WaitForExit();
                return process.ExitCode;
            }
        }

        private static string BuildProcessArguments(string[] args)
        {
            if (args == null || args.Length == 0)
            {
                return string.Empty;
            }

            List<string> quoted = new List<string>();
            foreach (string argument in args)
            {
                quoted.Add(QuoteForCommandLine(argument ?? string.Empty));
            }

            return string.Join(" ", quoted);
        }

        private static string QuoteForCommandLine(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return "\"\"";
            }

            bool needsQuotes = value.IndexOfAny(new[] { ' ', '\t', '\n', '\r', '"' }) >= 0;
            if (!needsQuotes)
            {
                return value;
            }

            StringBuilder builder = new StringBuilder();
            builder.Append('"');
            int backslashCount = 0;
            foreach (char character in value)
            {
                if (character == '\\')
                {
                    backslashCount++;
                    continue;
                }

                if (character == '"')
                {
                    builder.Append('\\', backslashCount * 2 + 1);
                    builder.Append('"');
                    backslashCount = 0;
                    continue;
                }

                if (backslashCount > 0)
                {
                    builder.Append('\\', backslashCount);
                    backslashCount = 0;
                }

                builder.Append(character);
            }

            if (backslashCount > 0)
            {
                builder.Append('\\', backslashCount * 2);
            }

            builder.Append('"');
            return builder.ToString();
        }

        private static void ExtractBundleTo(string workingDirectory, bool overwrite)
        {
            if (Directory.Exists(workingDirectory))
            {
                EnsureDirectoryTreeHasNoReparsePoints(workingDirectory);
                string[] existingEntries = Directory.GetFileSystemEntries(workingDirectory);
                if (existingEntries.Length > 0)
                {
                    if (!overwrite)
                    {
                        throw new InvalidOperationException("The target folder already exists and is not empty: " + workingDirectory);
                    }

                    Directory.Delete(workingDirectory, true);
                }
            }

            if (!Directory.Exists(workingDirectory))
            {
                Directory.CreateDirectory(workingDirectory);
            }

            ValidateDirectoryIsNotReparsePoint(workingDirectory, "installer extraction directory");

            string zipPath = Path.Combine(workingDirectory, "printRxer-bundle.zip");
            using (Stream resourceStream = Assembly.GetExecutingAssembly().GetManifestResourceStream(BundleResourceName))
            {
                if (resourceStream == null)
                {
                    throw new InvalidOperationException("The embedded printRxer bundle resource could not be found.");
                }

                using (FileStream output = File.Create(zipPath))
                {
                    resourceStream.CopyTo(output);
                }
            }

            ZipFile.ExtractToDirectory(zipPath, workingDirectory);
            TryDeleteFile(zipPath);
        }

        private static bool ShouldDeleteWorkingDirectory(string[] args, string workingDirectory)
        {
            if (string.IsNullOrWhiteSpace(workingDirectory))
            {
                return false;
            }

            InstallerOptions parsed;
            try
            {
                parsed = InstallerOptions.Parse(args);
            }
            catch
            {
                return false;
            }

            return string.IsNullOrWhiteSpace(parsed.ExtractOnlyDirectory) && !parsed.KeepExtractedFiles;
        }

        private static bool ContainsQuiet(string[] args)
        {
            foreach (string argument in args ?? new string[0])
            {
                if (string.Equals(argument, "--quiet", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }

        private static void TryDeleteDirectory(string path)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && Directory.Exists(path))
                {
                    EnsureDirectoryTreeHasNoReparsePoints(path);
                    Directory.Delete(path, true);
                }
            }
            catch
            {
            }
        }

        private static void TryDeleteFile(string path)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch
            {
            }
        }

        private static void ShowInfo(string message, string title)
        {
            MessageBox.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private static void ShowError(string message, string title)
        {
            MessageBox.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        private static string GetWindowsPowerShellPath()
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "WindowsPowerShell", "v1.0", "powershell.exe");
        }

        private static string CreateSecureWorkingDirectory()
        {
            string dataRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "printRxer");
            string stagingRoot = Path.Combine(dataRoot, "installed");
            DirectorySecurity security = BuildInstallerDirectorySecurity();

            // The process is elevated before extraction. Stage under the local
            // printRxer data root with Administrators/SYSTEM ACLs so a
            // non-elevated same-user process cannot race-modify the PowerShell
            // files before launch. The top-level install script later applies
            // the configured runtime-user ACL because the scheduled task runs
            // the agent from this retained extracted tree.
            EnsureDirectoryWithSecurity(dataRoot, security, "installer data root");
            EnsureDirectoryWithSecurity(stagingRoot, security, "installer staging root");

            for (int attempt = 0; attempt < 16; attempt++)
            {
                string candidate = Path.Combine(stagingRoot, "stage-" + CreateSecureRandomHexString(InstallerEntropyBytes));
                try
                {
                    if (Directory.Exists(candidate))
                    {
                        ValidateDirectoryIsNotReparsePoint(candidate, "installer staging directory");
                        continue;
                    }

                    DirectoryInfo candidateDirectory = new DirectoryInfo(candidate);
                    candidateDirectory.Create(security);
                    ValidateDirectoryIsNotReparsePoint(candidate, "installer staging directory");
                    return candidate;
                }
                catch (IOException)
                {
                    if (Directory.Exists(candidate))
                    {
                        continue;
                    }

                    throw;
                }
                catch (UnauthorizedAccessException)
                {
                    if (Directory.Exists(candidate))
                    {
                        continue;
                    }

                    throw;
                }
            }

            throw new InvalidOperationException("A secure installer working directory could not be created.");
        }

        private static string CreateUserWorkingDirectory()
        {
            string stagingRoot = Path.Combine(Path.GetTempPath(), "printRxer-installer");
            Directory.CreateDirectory(stagingRoot);

            for (int attempt = 0; attempt < 16; attempt++)
            {
                string candidate = Path.Combine(stagingRoot, "stage-" + CreateSecureRandomHexString(InstallerEntropyBytes));
                try
                {
                    Directory.CreateDirectory(candidate);
                    ValidateDirectoryIsNotReparsePoint(candidate, "installer staging directory");
                    return candidate;
                }
                catch (IOException)
                {
                    if (Directory.Exists(candidate))
                    {
                        continue;
                    }

                    throw;
                }
            }

            throw new InvalidOperationException("An installer working directory could not be created.");
        }

        private static void EnsureDirectoryWithSecurity(string path, DirectorySecurity security, string label)
        {
            DirectoryInfo directory = new DirectoryInfo(path);
            if (!directory.Exists)
            {
                directory.Create(security);
            }

            ValidateDirectoryIsNotReparsePoint(path, label);
            directory.SetAccessControl(security);
        }

        private static DirectorySecurity BuildInstallerDirectorySecurity()
        {
            DirectorySecurity security = new DirectorySecurity();
            SecurityIdentifier systemSid = new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null);
            SecurityIdentifier adminsSid = new SecurityIdentifier(WellKnownSidType.BuiltinAdministratorsSid, null);
            InheritanceFlags inheritance = InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit;

            security.SetAccessRuleProtection(true, false);
            security.SetOwner(adminsSid);
            security.AddAccessRule(new FileSystemAccessRule(systemSid, FileSystemRights.FullControl, inheritance, PropagationFlags.None, AccessControlType.Allow));
            security.AddAccessRule(new FileSystemAccessRule(adminsSid, FileSystemRights.FullControl, inheritance, PropagationFlags.None, AccessControlType.Allow));
            return security;
        }

        private static string CreateSecureRandomHexString(int byteCount)
        {
            byte[] bytes = new byte[byteCount];
            using (RandomNumberGenerator generator = RandomNumberGenerator.Create())
            {
                generator.GetBytes(bytes);
            }

            StringBuilder builder = new StringBuilder(byteCount * 2);
            foreach (byte value in bytes)
            {
                builder.Append(value.ToString("x2"));
            }

            return builder.ToString();
        }

        private static void ValidateDirectoryIsNotReparsePoint(string path, string label)
        {
            if (string.IsNullOrWhiteSpace(path) || !Directory.Exists(path))
            {
                return;
            }

            DirectoryInfo info = new DirectoryInfo(path);
            if ((info.Attributes & FileAttributes.ReparsePoint) != 0)
            {
                throw new InvalidOperationException("The " + label + " must not use a reparse point: " + path);
            }
        }

        private static void EnsureDirectoryTreeHasNoReparsePoints(string path)
        {
            // Cleanup paths are validated again so deletion does not follow a
            // junction or symlink planted after extraction.
            ValidateDirectoryIsNotReparsePoint(path, "installer target directory");

            foreach (string directory in Directory.EnumerateDirectories(path, "*", SearchOption.AllDirectories))
            {
                ValidateDirectoryIsNotReparsePoint(directory, "installer target directory");
            }
        }
    }
}
