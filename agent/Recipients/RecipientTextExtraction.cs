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
    internal sealed class SenderDetails
    {
        public string Name { get; set; }
        public string Organisation { get; set; }
        public string Phone { get; set; }
        public string HeaderPreview { get; set; }
        public string Summary { get; set; }
    }

    internal sealed class PrescriptionDetails
    {
        public string RxName { get; set; }
        public string PatientName { get; set; }
    }

    internal static class PhoneNumberUtilities
    {
        public static string ExtractFirstPhoneNumber(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return string.Empty;
            }

            int start = -1;
            int digitCount = 0;
            for (int index = 0; index < value.Length; index++)
            {
                char character = value[index];
                if (IsPhoneCharacter(character))
                {
                    if (start < 0)
                    {
                        start = index;
                        digitCount = 0;
                    }

                    if (char.IsDigit(character))
                    {
                        digitCount++;
                    }

                    continue;
                }

                string candidate = FinalizeCandidate(value, start, index - 1, digitCount);
                if (!string.IsNullOrWhiteSpace(candidate))
                {
                    return candidate;
                }

                start = -1;
                digitCount = 0;
            }

            return FinalizeCandidate(value, start, value.Length - 1, digitCount);
        }

        public static bool ContainsPhoneNumber(string value)
        {
            return !string.IsNullOrWhiteSpace(ExtractFirstPhoneNumber(value));
        }

        private static bool IsPhoneCharacter(char character)
        {
            return char.IsDigit(character) || character == '+' || character == ' ' || character == '-' || character == '(' || character == ')';
        }

        private static string FinalizeCandidate(string source, int start, int end, int digitCount)
        {
            if (start < 0 || end < start || digitCount < 8)
            {
                return string.Empty;
            }

            string candidate = source.Substring(start, end - start + 1).Trim();
            if (string.IsNullOrWhiteSpace(candidate))
            {
                return string.Empty;
            }

            if (!char.IsDigit(candidate[0]) && candidate[0] != '+')
            {
                return string.Empty;
            }

            return TextUtilities.NormalizeWhitespace(candidate);
        }
    }

    internal static class SenderDetailsExtractor
    {
        private static readonly string[] OrganisationKeywords =
        {
            "practice", "clinic", "surgery", "hospital", "medical", "centre", "center", "health", "dispensary", "pharmacy", "gp"
        };

        private static readonly string[] ExcludedPrefixes =
        {
            "attn", "to", "patient", "dob", "date", "item", "medicine", "medication", "drug", "dose", "sig", "qty", "repeat", "prescription",
            "open", "find", "move", "edit", "mail", "while", "please"
        };

        public static SenderDetails Extract(string extractedText)
        {
            List<string> lines = (extractedText ?? string.Empty)
                .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                .Select(CleanLine)
                .Where(line => !string.IsNullOrWhiteSpace(line))
                .Take(20)
                .ToList();

            SenderDetails details = new SenderDetails();
            details.HeaderPreview = string.Join(" | ", GetHeaderLines(lines).Take(3));
            details.Name = ExtractName(lines);
            details.Organisation = ExtractOrganisation(lines, details.Name);
            details.Phone = ExtractPhone(lines);
            details.Summary = BuildSummary(details, lines);
            return details;
        }

        private static IEnumerable<string> GetHeaderLines(List<string> lines)
        {
            return lines.Where(line => !IsExcludedLine(line)).Take(4);
        }

        private static string ExtractName(List<string> lines)
        {
            foreach (string line in lines)
            {
                Match labeled = Regex.Match(line, @"^(?:from|prescriber|doctor|consultant|sender)\s*[:\-]\s*(.+)$", RegexOptions.IgnoreCase);
                if (labeled.Success)
                {
                    return CleanLine(labeled.Groups[1].Value);
                }
            }

            foreach (string line in lines)
            {
                if (Regex.IsMatch(line, @"^\s*(dr|dr\.)\s+", RegexOptions.IgnoreCase))
                {
                    return line;
                }
            }

            return string.Empty;
        }

        private static string ExtractOrganisation(List<string> lines, string senderName)
        {
            foreach (string line in lines)
            {
                if (string.Equals(line, senderName, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                string normalized = line.ToLowerInvariant();
                if (OrganisationKeywords.Any(keyword => normalized.Contains(keyword)))
                {
                    return line;
                }
            }

            return string.Empty;
        }

        private static string ExtractPhone(List<string> lines)
        {
            foreach (string line in lines)
            {
                string phone = PhoneNumberUtilities.ExtractFirstPhoneNumber(line);
                if (!string.IsNullOrWhiteSpace(phone))
                {
                    return phone;
                }
            }

            return string.Empty;
        }

        private static string BuildSummary(SenderDetails details, List<string> lines)
        {
            List<string> parts = new List<string>();
            if (!string.IsNullOrWhiteSpace(details.Name))
            {
                parts.Add(details.Name);
            }

            if (!string.IsNullOrWhiteSpace(details.Organisation) && !parts.Any(part => string.Equals(part, details.Organisation, StringComparison.OrdinalIgnoreCase)))
            {
                parts.Add(details.Organisation);
            }

            if (!string.IsNullOrWhiteSpace(details.Phone))
            {
                parts.Add(details.Phone);
            }

            if (parts.Count == 0)
            {
                return string.Empty;
            }

            return string.Join(" / ", parts.Take(3));
        }

        private static bool IsExcludedLine(string line)
        {
            string normalized = (line ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(normalized))
            {
                return true;
            }

            string lower = normalized.ToLowerInvariant();
            int alphabeticCount = Regex.Matches(lower, "[a-z]").Count;
            if (alphabeticCount < 4)
            {
                return true;
            }

            return ExcludedPrefixes.Any(prefix => lower.StartsWith(prefix + ":", StringComparison.OrdinalIgnoreCase) || lower.StartsWith(prefix + " ", StringComparison.OrdinalIgnoreCase));
        }

        private static string CleanLine(string value)
        {
            return TextUtilities.NormalizeWhitespace(value);
        }
    }

    internal static class PrescriptionDetailsExtractor
    {
        private static readonly string[] ExcludedPrefixes =
        {
            "attn", "to", "from", "prescriber", "doctor", "consultant", "sender", "date", "dob", "address", "phone", "tel", "signature",
            "directions", "sig", "qty", "repeat", "practice", "clinic", "hospital"
        };

        public static PrescriptionDetails Extract(string extractedText)
        {
            List<string> lines = (extractedText ?? string.Empty)
                .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                .Select(TextUtilities.NormalizeWhitespace)
                .Where(line => !string.IsNullOrWhiteSpace(line))
                .Take(80)
                .ToList();

            return new PrescriptionDetails
            {
                PatientName = ExtractLabeledValue(lines, "patient"),
                RxName = ExtractRxName(lines)
            };
        }

        private static string ExtractLabeledValue(List<string> lines, string label)
        {
            foreach (string line in lines)
            {
                Match labeled = Regex.Match(line, @"^(?:" + Regex.Escape(label) + @")\s*[:\-]\s*(.+)$", RegexOptions.IgnoreCase);
                if (labeled.Success)
                {
                    return TextUtilities.NormalizeWhitespace(labeled.Groups[1].Value);
                }
            }

            return string.Empty;
        }

        private static string ExtractRxName(List<string> lines)
        {
            foreach (string line in lines)
            {
                Match labeled = Regex.Match(line, @"^(?:medicine|medication|drug|item|rx)\s*[:\-]\s*(.+)$", RegexOptions.IgnoreCase);
                if (labeled.Success && LooksLikeRxLine(labeled.Groups[1].Value))
                {
                    return TextUtilities.NormalizeWhitespace(labeled.Groups[1].Value);
                }
            }

            foreach (string line in lines)
            {
                if (LooksLikeRxLine(line))
                {
                    return TextUtilities.NormalizeWhitespace(line);
                }
            }

            return string.Empty;
        }

        private static bool LooksLikeRxLine(string value)
        {
            string line = TextUtilities.NormalizeWhitespace(value);
            if (string.IsNullOrWhiteSpace(line) || line.Length > 140)
            {
                return false;
            }

            string lower = line.ToLowerInvariant();
            if (ExcludedPrefixes.Any(prefix => lower.StartsWith(prefix + ":", StringComparison.OrdinalIgnoreCase) || lower.StartsWith(prefix + " ", StringComparison.OrdinalIgnoreCase)))
            {
                return false;
            }

            if (PhoneNumberUtilities.ContainsPhoneNumber(line))
            {
                return false;
            }

            return Regex.IsMatch(
                lower,
                @"\b(\d+(?:\.\d+)?\s?(mg|mcg|g|ml|units?)|tablet(?:s)?|capsule(?:s)?|cream|ointment|solution|suspension|inhaler|patch(?:es)?|spray|drops?)\b",
                RegexOptions.IgnoreCase);
        }
    }

    internal static class RecipientSearchText
    {
        public static string NormalizeForSearch(string value)
        {
            return Normalize(value);
        }

        private static string Normalize(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return string.Empty;
            }

            string upper = value.ToUpperInvariant();
            string normalized = Regex.Replace(upper, "[^A-Z0-9]+", " ");
            return Regex.Replace(normalized, "\\s+", " ").Trim();
        }
    }

}
