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
    internal sealed class OutlookResult
    {
        public string Status { get; set; }
        public string ActualRecipient { get; set; }
        public string EntryId { get; set; }
    }

    // OutlookMailer is the only active handoff point to software that can move
    // mail off the machine. It automates the locally installed Outlook client
    // through COM; this process does not open direct HTTP or SMTP connections.
    internal static class OutlookMailer
    {
        private static readonly Guid OutlookApplicationClsid = new Guid("0006F03A-0000-0000-C000-000000000046");

        public static OutlookResult Compose(MailSettings settings, string attachmentPath, Dictionary<string, string> tokens, string matchedRecipientEmail)
        {
            object outlook = null;
            object mailItem = null;
            object attachments = null;

            try
            {
                // Handoff happens through the local Outlook profile already
                // configured on the workstation. Any later network activity is
                // performed by Outlook under that existing account policy.
                outlook = CreateVerifiedOutlookApplication();
                EnsureSessionLoggedOn(outlook);
                mailItem = InvokeMethod(outlook, "CreateItem", 0);

                string actualRecipient = string.IsNullOrWhiteSpace(settings.RecipientOverride) ? matchedRecipientEmail : ExpandTemplate(settings.RecipientOverride, tokens);
                SetProperty(mailItem, "To", actualRecipient);
                if (!string.IsNullOrWhiteSpace(settings.Cc)) SetProperty(mailItem, "CC", ExpandTemplate(settings.Cc, tokens));
                if (!string.IsNullOrWhiteSpace(settings.Bcc)) SetProperty(mailItem, "BCC", ExpandTemplate(settings.Bcc, tokens));
                SetProperty(mailItem, "Subject", ExpandTemplate(settings.SubjectTemplate, tokens));
                SetProperty(mailItem, "Body", ExpandTemplate(settings.BodyTemplate, tokens));
                ResolveRecipients(mailItem);

                if (!string.IsNullOrWhiteSpace(settings.SendUsingAccountSmtp))
                {
                    AssignSendAccountOrThrow(outlook, mailItem, settings.SendUsingAccountSmtp);
                }

                attachments = GetProperty(mailItem, "Attachments");
                InvokeMethod(attachments, "Add", attachmentPath);

                string mode = MailSettings.NormalizeReviewMode(settings != null ? settings.SendMode : null);
                string status;
                string entryId = null;
                if (string.Equals(mode, "Send", StringComparison.OrdinalIgnoreCase))
                {
                    InvokeMethod(mailItem, "Save");
                    entryId = TryGetEntryId(mailItem);
                    InvokeMethod(mailItem, "Send");
                    status = "Sent";
                }
                else if (string.Equals(mode, "SaveDraft", StringComparison.OrdinalIgnoreCase))
                {
                    InvokeMethod(mailItem, "Save");
                    entryId = TryGetEntryId(mailItem);
                    status = "DraftSaved";
                }
                else
                {
                    InvokeMethod(mailItem, "Save");
                    entryId = TryGetEntryId(mailItem);
                    InvokeMethod(mailItem, "Display", false);
                    status = "Displayed";
                }

                if (string.IsNullOrWhiteSpace(entryId))
                {
                    entryId = TryGetEntryId(mailItem);
                }

                return new OutlookResult
                {
                    Status = status,
                    ActualRecipient = actualRecipient,
                    EntryId = entryId
                };
            }
            finally
            {
                ReleaseComObject(attachments);
                ReleaseComObject(mailItem);
                ReleaseComObject(outlook);
            }
        }

        public static string GetRegistrationSelfTestPath()
        {
            return ValidateOutlookRegistration();
        }

        public static string RunActivationSelfTest()
        {
            object outlook = null;
            try
            {
                string executablePath = ValidateOutlookRegistration();
                outlook = CreateVerifiedOutlookApplication();
                EnsureSessionLoggedOn(outlook);
                string version = Convert.ToString(GetProperty(outlook, "Version"), CultureInfo.InvariantCulture);
                if (string.IsNullOrWhiteSpace(version))
                {
                    version = "unknown version";
                }

                return "Activated Outlook " + version + " via " + executablePath;
            }
            finally
            {
                ReleaseComObject(outlook);
            }
        }

        public static string RunSendAccountSelfTest(string smtpAddress)
        {
            string expectedAddress = (smtpAddress ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(expectedAddress))
            {
                throw new InvalidOperationException("No Outlook send account override is configured.");
            }

            object outlook = null;
            object account = null;
            try
            {
                outlook = CreateVerifiedOutlookApplication();
                EnsureSessionLoggedOn(outlook);

                string matchedAddress;
                if (!TryFindMatchingAccount(outlook, expectedAddress, out account, out matchedAddress))
                {
                    throw new InvalidOperationException("The configured Outlook send account was not found in the current profile: " + expectedAddress);
                }

                return "Matched Outlook account " + matchedAddress;
            }
            finally
            {
                ReleaseComObject(account);
                ReleaseComObject(outlook);
            }
        }

        private static object CreateVerifiedOutlookApplication()
        {
            // Instantiate Outlook only after validating where the COM
            // registration points, so a hijacked ProgID/CLSID target is less
            // likely to be trusted implicitly.
            ValidateOutlookRegistration();
            Type outlookType = Type.GetTypeFromCLSID(OutlookApplicationClsid, true);
            return Activator.CreateInstance(outlookType);
        }

        private static string ValidateOutlookRegistration()
        {
            // Resolve the COM server path from the known Outlook CLSID and
            // require a real OUTLOOK.EXE in Program Files before activation.
            string registryPath = @"CLSID\{" + OutlookApplicationClsid.ToString().ToUpperInvariant() + @"}\LocalServer32";
            using (RegistryKey key = Registry.ClassesRoot.OpenSubKey(registryPath))
            {
                string command = key != null ? Convert.ToString(key.GetValue(null), CultureInfo.InvariantCulture) : null;
                string executablePath = ExtractExecutablePath(command);
                if (string.IsNullOrWhiteSpace(executablePath))
                {
                    throw new InvalidOperationException("The Outlook COM registration could not be resolved.");
                }

                string fullPath = Path.GetFullPath(Environment.ExpandEnvironmentVariables(executablePath));
                if (!File.Exists(fullPath))
                {
                    throw new FileNotFoundException("The Outlook COM server path was not found.", fullPath);
                }

                if (!string.Equals(Path.GetFileName(fullPath), "OUTLOOK.EXE", StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException("The Outlook COM registration does not point to OUTLOOK.EXE.");
                }

                if (!IsUnderProgramFiles(fullPath))
                {
                    throw new InvalidOperationException("The Outlook COM registration does not point to a trusted Program Files location.");
                }

                return fullPath;
            }
        }

        private static string ExtractExecutablePath(string command)
        {
            if (string.IsNullOrWhiteSpace(command))
            {
                return string.Empty;
            }

            string trimmed = command.Trim();
            if (trimmed.StartsWith("\"", StringComparison.Ordinal))
            {
                int endQuote = trimmed.IndexOf('"', 1);
                if (endQuote > 1)
                {
                    return trimmed.Substring(1, endQuote - 1);
                }
            }

            int executableIndex = trimmed.IndexOf(".exe", StringComparison.OrdinalIgnoreCase);
            if (executableIndex > 0)
            {
                return trimmed.Substring(0, executableIndex + 4);
            }

            int commandIndex = trimmed.IndexOf(".com", StringComparison.OrdinalIgnoreCase);
            if (commandIndex > 0)
            {
                return trimmed.Substring(0, commandIndex + 4);
            }

            int firstSpace = trimmed.IndexOf(' ');
            return firstSpace > 0 ? trimmed.Substring(0, firstSpace) : trimmed;
        }

        private static bool IsUnderProgramFiles(string path)
        {
            string fullPath = Path.GetFullPath(path);
            string programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            string programFilesX86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);

            return StartsWithDirectory(fullPath, programFiles) || StartsWithDirectory(fullPath, programFilesX86);
        }

        private static bool StartsWithDirectory(string path, string root)
        {
            if (string.IsNullOrWhiteSpace(path) || string.IsNullOrWhiteSpace(root))
            {
                return false;
            }

            string normalizedPath = Path.GetFullPath(path).TrimEnd(Path.DirectorySeparatorChar);
            string normalizedRoot = Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar);
            return normalizedPath.StartsWith(normalizedRoot + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)
                || string.Equals(normalizedPath, normalizedRoot, StringComparison.OrdinalIgnoreCase);
        }

        private static string TryGetEntryId(object mailItem)
        {
            try
            {
                return Convert.ToString(GetProperty(mailItem, "EntryID"), CultureInfo.InvariantCulture);
            }
            catch
            {
                return string.Empty;
            }
        }

        private static void EnsureSessionLoggedOn(object outlook)
        {
            object session = null;
            try
            {
                // Compose and self-test both require a usable Outlook/MAPI
                // session in the current user context.
                session = InvokeMethod(outlook, "GetNamespace", "MAPI");
                InvokeMethod(session, "Logon", Type.Missing, Type.Missing, false, false);
            }
            finally
            {
                ReleaseComObject(session);
            }
        }

        private static void ResolveRecipients(object mailItem)
        {
            object recipients = null;
            try
            {
                recipients = GetProperty(mailItem, "Recipients");
                InvokeMethod(recipients, "ResolveAll");
            }
            finally
            {
                ReleaseComObject(recipients);
            }
        }

        private static string ExpandTemplate(string template, Dictionary<string, string> tokens)
        {
            string result = template ?? string.Empty;
            foreach (KeyValuePair<string, string> pair in tokens)
            {
                result = result.Replace("{" + pair.Key + "}", pair.Value ?? string.Empty);
            }

            return result;
        }

        private static void AssignSendAccountOrThrow(object outlook, object mailItem, string smtpAddress)
        {
            string expectedAddress = (smtpAddress ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(expectedAddress))
            {
                throw new InvalidOperationException("The Outlook send account override is blank.");
            }

            object account = null;
            try
            {
                string matchedAddress;
                if (!TryFindMatchingAccount(outlook, expectedAddress, out account, out matchedAddress))
                {
                    throw new InvalidOperationException("The configured Outlook send account was not found in the current profile: " + expectedAddress);
                }

                SetProperty(mailItem, "SendUsingAccount", account);
            }
            finally
            {
                ReleaseComObject(account);
            }
        }

        private static bool TryFindMatchingAccount(object outlook, string smtpAddress, out object matchedAccount, out string matchedAddress)
        {
            string expectedAddress = (smtpAddress ?? string.Empty).Trim();
            object session = null;
            object accounts = null;
            matchedAccount = null;
            matchedAddress = string.Empty;
            try
            {
                // Account selection stays inside Outlook's own configured
                // account list. If no exact SMTP match is found, the profile's
                // normal default account is no longer trusted implicitly once an
                // explicit override has been configured.
                session = GetProperty(outlook, "Session");
                accounts = GetProperty(session, "Accounts");
                IEnumerable enumerable = accounts as IEnumerable;
                if (enumerable == null)
                {
                    return false;
                }

                foreach (object account in enumerable)
                {
                    string candidate = Convert.ToString(GetProperty(account, "SmtpAddress"), CultureInfo.InvariantCulture);
                    if (string.Equals((candidate ?? string.Empty).Trim(), expectedAddress, StringComparison.OrdinalIgnoreCase))
                    {
                        matchedAccount = account;
                        matchedAddress = candidate;
                        return true;
                    }

                    ReleaseComObject(account);
                }

                return false;
            }
            finally
            {
                ReleaseComObject(accounts);
                ReleaseComObject(session);
            }
        }

        private static object GetProperty(object target, string name)
        {
            try
            {
                return target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, null, CultureInfo.InvariantCulture);
            }
            catch (TargetInvocationException ex)
            {
                throw CreateInvocationException("property", name, ex);
            }
        }

        private static void SetProperty(object target, string name, object value)
        {
            try
            {
                target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new object[] { value }, CultureInfo.InvariantCulture);
            }
            catch (TargetInvocationException ex)
            {
                throw CreateInvocationException("property", name, ex);
            }
        }

        private static object InvokeMethod(object target, string name, params object[] arguments)
        {
            try
            {
                return target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, arguments, CultureInfo.InvariantCulture);
            }
            catch (TargetInvocationException ex)
            {
                throw CreateInvocationException("method", name, ex);
            }
        }

        private static Exception CreateInvocationException(string memberType, string memberName, TargetInvocationException ex)
        {
            Exception inner = ex;
            while (inner is TargetInvocationException && inner.InnerException != null)
            {
                inner = inner.InnerException;
            }

            return new InvalidOperationException(
                string.Format(CultureInfo.InvariantCulture, "Outlook COM {0} '{1}' failed: {2}", memberType, memberName, inner.Message),
                inner);
        }

        private static void ReleaseComObject(object value)
        {
            if (value != null && Marshal.IsComObject(value))
            {
                try
                {
                    Marshal.FinalReleaseComObject(value);
                }
                catch
                {
                }
            }
        }
    }

}
