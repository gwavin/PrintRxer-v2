using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Diagnostics;
using System.IO;
using System.Linq;
using Microsoft.Win32;
using System.Security.AccessControl;
using System.Security.Cryptography;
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
    internal static class TextUtilities
    {
        public static string NormalizeWhitespace(string value)
        {
            return Regex.Replace((value ?? string.Empty).Trim(), @"\s+", " ");
        }
    }

    internal static class XmlUtilities
    {
        public static XDocument LoadSafeDocument(Stream stream)
        {
            XmlReaderSettings settings = new XmlReaderSettings();
            settings.DtdProcessing = DtdProcessing.Prohibit;
            settings.XmlResolver = null;

            using (XmlReader reader = XmlReader.Create(stream, settings))
            {
                return XDocument.Load(reader);
            }
        }
    }

    internal static class JsonUtilities
    {
        private static readonly Type[] KnownTypes = new[]
        {
            typeof(Dictionary<string, object>),
            typeof(List<Dictionary<string, object>>),
            typeof(List<object>),
            typeof(Dictionary<string, string>),
            typeof(List<string>),
            typeof(string),
            typeof(int),
            typeof(long),
            typeof(bool),
            typeof(double),
            typeof(decimal)
        };

        public static void SerializeToFile(string path, object data)
        {
            Type type = data != null ? data.GetType() : typeof(object);
            DataContractJsonSerializer serializer = CreateSerializer(type);
            using (FileStream stream = File.Create(path))
            {
                serializer.WriteObject(stream, data);
            }
        }

        public static T DeserializeFromFile<T>(string path)
        {
            DataContractJsonSerializer serializer = CreateSerializer(typeof(T));
            byte[] bytes = File.ReadAllBytes(path);
            int offset = 0;
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            {
                offset = 3;
            }

            using (MemoryStream stream = new MemoryStream(bytes, offset, bytes.Length - offset, false))
            {
                object value = serializer.ReadObject(stream);
                return value is T ? (T)value : default(T);
            }
        }

        private static DataContractJsonSerializer CreateSerializer(Type type)
        {
            return new DataContractJsonSerializer(
                type,
                new DataContractJsonSerializerSettings
                {
                    UseSimpleDictionaryFormat = true,
                    KnownTypes = KnownTypes
                });
        }
    }

    internal static class RandomNameUtilities
    {
        public static string CreateHexSuffix(int byteCount)
        {
            if (byteCount <= 0)
            {
                throw new ArgumentOutOfRangeException("byteCount");
            }

            byte[] bytes = new byte[byteCount];
            using (RandomNumberGenerator generator = RandomNumberGenerator.Create())
            {
                generator.GetBytes(bytes);
            }

            StringBuilder builder = new StringBuilder(byteCount * 2);
            foreach (byte value in bytes)
            {
                builder.Append(value.ToString("x2", CultureInfo.InvariantCulture));
            }

            return builder.ToString();
        }
    }

    internal static class RuntimeUserUtilities
    {
        public static string CurrentUserName
        {
            get { return WindowsIdentity.GetCurrent().Name ?? string.Empty; }
        }

        public static string CurrentUserSid
        {
            get
            {
                SecurityIdentifier sid = WindowsIdentity.GetCurrent().User;
                return sid == null ? string.Empty : sid.Value;
            }
        }

        public static string CurrentSafeUserKey
        {
            get
            {
                string sid = CurrentUserSid;
                if (!string.IsNullOrWhiteSpace(sid))
                {
                    return "sid-" + sid.Replace("-", "_");
                }

                return "user-" + Regex.Replace(CurrentUserName, @"[^A-Za-z0-9_.-]+", "_");
            }
        }
    }

    internal static class PathSecurityUtilities
    {
        private static readonly SecurityIdentifier BuiltinUsersSid = new SecurityIdentifier(WellKnownSidType.BuiltinUsersSid, null);
        private static readonly SecurityIdentifier AuthenticatedUsersSid = new SecurityIdentifier(WellKnownSidType.AuthenticatedUserSid, null);
        private static readonly SecurityIdentifier EveryoneSid = new SecurityIdentifier(WellKnownSidType.WorldSid, null);
        public static void ValidateDirectorySecurity(string path, string label, bool allowBroadWriteAccess)
        {
            if (string.IsNullOrWhiteSpace(path) || !Directory.Exists(path))
            {
                return;
            }

            DirectoryInfo info = new DirectoryInfo(path);
            // Runtime paths must stay as plain directories. Reparse points would
            // allow the live working tree to be redirected after installation.
            if ((info.Attributes & FileAttributes.ReparsePoint) != 0)
            {
                throw new InvalidOperationException("The " + label + " uses a reparse point, which is not permitted: " + path);
            }

            // The stricter ACL check is scoped to ProgramData-hosted working
            // paths, where broad local write access would let another user
            // interfere with captured jobs or archived PHI.
            if (!IsUnderProgramData(path))
            {
                return;
            }

            DirectorySecurity security = Directory.GetAccessControl(path, AccessControlSections.Access);
            AuthorizationRuleCollection rules = security.GetAccessRules(true, true, typeof(SecurityIdentifier));
            foreach (FileSystemAccessRule rule in rules.OfType<FileSystemAccessRule>())
            {
                if (rule.AccessControlType != AccessControlType.Allow)
                {
                    continue;
                }

                SecurityIdentifier sid = rule.IdentityReference as SecurityIdentifier;
                if (sid == null)
                {
                    continue;
                }

                if (!sid.Equals(BuiltinUsersSid) && !sid.Equals(AuthenticatedUsersSid) && !sid.Equals(EveryoneSid))
                {
                    continue;
                }

                if (HasDangerousWriteAccess(rule.FileSystemRights) && !allowBroadWriteAccess)
                {
                    throw new InvalidOperationException("The " + label + " grants write access to a broad Windows group (" + sid.Value + "), which is not permitted: " + path);
                }
            }
        }

        private static bool HasDangerousWriteAccess(FileSystemRights rights)
        {
            FileSystemRights[] dangerousRights =
            {
                FileSystemRights.FullControl,
                FileSystemRights.Modify,
                FileSystemRights.Write,
                FileSystemRights.WriteData,
                FileSystemRights.CreateDirectories,
                FileSystemRights.CreateFiles,
                FileSystemRights.AppendData,
                FileSystemRights.Delete,
                FileSystemRights.DeleteSubdirectoriesAndFiles,
                FileSystemRights.ChangePermissions,
                FileSystemRights.TakeOwnership
            };

            foreach (FileSystemRights dangerousRight in dangerousRights)
            {
                if ((rights & dangerousRight) == dangerousRight)
                {
                    return true;
                }
            }

            return false;
        }

        public static void ValidateRuntimePaths(WorkingPaths paths, AppConfig config, string configPath)
        {
            bool allowBroadWriteAccess = config != null && config.Processing != null && config.Processing.RequireJobOwnerMatch;
            ValidateDirectorySecurity(paths.Root, "PrintRxer working root", allowBroadWriteAccess);
            ValidateDirectorySecurity(paths.Incoming, "PrintRxer incoming directory", allowBroadWriteAccess);
            ValidateDirectorySecurity(paths.Processing, "PrintRxer processing directory", allowBroadWriteAccess);
            ValidateDirectorySecurity(paths.Archive, "PrintRxer archive directory", allowBroadWriteAccess);
            ValidateDirectorySecurity(paths.Logs, "PrintRxer logs directory", allowBroadWriteAccess);

            string recipientSource = config != null && config.Paths != null ? config.Paths.RecipientsCsvPath : null;
            if (!string.IsNullOrWhiteSpace(recipientSource))
            {
                string recipientAbsolutePath = ResolvePathFromConfig(Path.GetDirectoryName(configPath), recipientSource);
                string recipientDirectory = Directory.Exists(recipientAbsolutePath) ? recipientAbsolutePath : Path.GetDirectoryName(recipientAbsolutePath);
                ValidateDirectorySecurity(recipientDirectory, "PrintRxer recipient data directory", false);
            }
        }

        private static string ResolvePathFromConfig(string basePath, string path)
        {
            string expanded = Environment.ExpandEnvironmentVariables(path);
            if (Path.IsPathRooted(expanded))
            {
                return Path.GetFullPath(expanded);
            }

            return Path.GetFullPath(Path.Combine(basePath, expanded));
        }

        private static bool IsUnderProgramData(string path)
        {
            string programData = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);
            if (string.IsNullOrWhiteSpace(programData))
            {
                programData = Path.Combine(Path.GetPathRoot(Environment.SystemDirectory), "ProgramData");
            }

            string fullPath = Path.GetFullPath(path).TrimEnd(Path.DirectorySeparatorChar);
            string fullProgramData = Path.GetFullPath(programData).TrimEnd(Path.DirectorySeparatorChar);
            return fullPath.StartsWith(fullProgramData, StringComparison.OrdinalIgnoreCase);
        }
    }

    internal static class PrintSpoolerNativeMethods
    {
        public const int JOB_CONTROL_DELETE = 5;

        [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "OpenPrinterW")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool OpenPrinter(string printerName, out IntPtr printerHandle, IntPtr defaults);

        [DllImport("winspool.drv", SetLastError = true, EntryPoint = "SetJobW")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetJob(IntPtr printerHandle, int jobId, int level, IntPtr jobData, int command);

        [DllImport("winspool.drv", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool ClosePrinter(IntPtr printerHandle);
    }

}
