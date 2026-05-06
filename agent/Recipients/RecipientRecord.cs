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
    internal sealed class RecipientRecord
    {
        public string RecipientName { get; set; }
        public string EmailAddress { get; set; }
        public List<string> Aliases { get; set; }
        public List<string> SearchTerms { get; set; }
        public string SearchText { get; set; }

        public static List<RecipientRecord> Load(string configPath, AppConfig config)
        {
            string ignoredWarning;
            return Load(configPath, config, out ignoredWarning);
        }

        internal static string InspectDataSource(string configPath, AppConfig config, out string warningMessage)
        {
            RecipientDataSourceSelection selection = ResolveRecipientDataPath(
                Path.GetDirectoryName(configPath),
                config.Paths.RecipientsCsvPath,
                config.Recipients.PreferredFilePrefix);
            warningMessage = selection.WarningMessage;
            return selection.SelectedPath;
        }

        // Recipient data is loaded from a local CSV or workbook path. The
        // active runtime does not query a remote address book service here.
        public static List<RecipientRecord> Load(string configPath, AppConfig config, out string warningMessage)
        {
            List<RecipientRecord> recipients = new List<RecipientRecord>();
            warningMessage = null;
            string recipientPath = InspectDataSource(configPath, config, out warningMessage);

            if (!File.Exists(recipientPath))
            {
                throw new FileNotFoundException("Recipient data file not found.", recipientPath);
            }

            RecipientTableData table = LoadRecipientTable(recipientPath);
            if (table.Headers == null || table.Headers.Length == 0)
            {
                return recipients;
            }

            Dictionary<string, int> indexByName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < table.Headers.Length; i++)
            {
                string headerName = NormalizeSearchValue(table.Headers[i]);
                if (!string.IsNullOrWhiteSpace(headerName) && !indexByName.ContainsKey(headerName))
                {
                    indexByName[headerName] = i;
                }
            }

            string nameColumn = ResolveColumnName(indexByName, config.Recipients.NameColumn, "RecipientName", "Name", "Display Name", "Full Name", "Company");
            string emailColumn = ResolveColumnName(indexByName, config.Recipients.EmailColumn, "EmailAddress", "E-mail Address", "Healthmail Email", "Email", "Email Address");
            string activeColumn = ResolveColumnName(indexByName, config.Recipients.ActiveColumn, "Active");
            string matchTermsColumn = ResolveColumnName(indexByName, config.Recipients.MatchTermsColumn, "MatchTerms", "Match Terms", "Aliases", "Alias");
            List<string> searchColumns = BuildSearchColumns(indexByName, nameColumn, emailColumn, activeColumn, matchTermsColumn);
            bool hasExplicitMatchTerms = HasColumn(indexByName, matchTermsColumn);

            foreach (string[] fields in table.Rows)
            {
                if (fields == null || fields.Length == 0)
                {
                    continue;
                }

                string activeValue = GetField(fields, indexByName, activeColumn);
                if (!string.IsNullOrWhiteSpace(activeValue))
                {
                    string normalizedActive = activeValue.Trim().ToUpperInvariant();
                    if (normalizedActive == "0" || normalizedActive == "FALSE" || normalizedActive == "NO")
                    {
                        continue;
                    }
                }

                string name = GetField(fields, indexByName, nameColumn);
                string email = GetField(fields, indexByName, emailColumn);
                if (string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(email))
                {
                    continue;
                }

                HashSet<string> aliasSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                HashSet<string> searchTermSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                string rawAliases = GetField(fields, indexByName, matchTermsColumn);
                string separator = string.IsNullOrWhiteSpace(config.Recipients.AliasSeparator) ? ";" : config.Recipients.AliasSeparator;
                if (hasExplicitMatchTerms && !string.IsNullOrWhiteSpace(rawAliases))
                {
                    string[] split = rawAliases.Split(new string[] { separator }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string alias in split)
                    {
                        AddValue(aliasSet, alias);
                    }
                }

                AddGeneratedAliases(aliasSet, fields, indexByName, name);
                AddValue(searchTermSet, name);
                AddValue(searchTermSet, email);
                foreach (string alias in aliasSet)
                {
                    searchTermSet.Add(alias);
                }

                foreach (string columnName in searchColumns)
                {
                    AddValue(searchTermSet, GetField(fields, indexByName, columnName));
                }

                List<string> aliases = aliasSet.ToList();
                List<string> searchTerms = searchTermSet.ToList();
                recipients.Add(new RecipientRecord
                {
                    RecipientName = name,
                    EmailAddress = email,
                    Aliases = aliases,
                    SearchTerms = searchTerms,
                    SearchText = RecipientSearchText.NormalizeForSearch(name + " " + email + " " + string.Join(" ", searchTerms.ToArray()))
                });
            }

            return recipients;
        }

        internal static RecipientValidationReport Validate(string configPath, AppConfig config, int maxAgeDays)
        {
            RecipientValidationReport report = new RecipientValidationReport
            {
                Issues = new List<RecipientValidationIssue>()
            };

            Action<string, string, string> addIssue = (severity, code, details) =>
            {
                report.Issues.Add(
                    new RecipientValidationIssue
                    {
                        Severity = severity,
                        Code = code,
                        Details = details
                    });

                switch ((severity ?? string.Empty).ToUpperInvariant())
                {
                    case "ERROR":
                        report.ErrorCount++;
                        break;
                    case "WARN":
                    case "WARNING":
                        report.WarningCount++;
                        break;
                    default:
                        report.InfoCount++;
                        break;
                }
            };

            string warningMessage;
            string recipientPath = InspectDataSource(configPath, config, out warningMessage);
            report.SelectedPath = recipientPath;
            if (!string.IsNullOrWhiteSpace(warningMessage))
            {
                addIssue("WARN", "Selection", warningMessage);
            }

            if (!File.Exists(recipientPath))
            {
                addIssue("ERROR", "MissingFile", "Recipient data file not found: " + recipientPath);
                return report;
            }

            FileInfo fileInfo = new FileInfo(recipientPath);
            if (maxAgeDays > 0)
            {
                DateTime staleBeforeUtc = DateTime.UtcNow.AddDays(-maxAgeDays);
                if (fileInfo.LastWriteTimeUtc < staleBeforeUtc)
                {
                    addIssue(
                        "WARN",
                        "StaleFile",
                        "Recipient file is older than " + maxAgeDays.ToString(CultureInfo.InvariantCulture) + " days: " + fileInfo.LastWriteTimeUtc.ToString("u", CultureInfo.InvariantCulture));
                }
            }

            RecipientTableData table = LoadRecipientTable(recipientPath);
            if (table.Headers == null || table.Headers.Length == 0)
            {
                addIssue("ERROR", "EmptyTable", "Recipient file does not contain a readable header row.");
                return report;
            }

            Dictionary<string, int> indexByName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < table.Headers.Length; i++)
            {
                string headerName = NormalizeSearchValue(table.Headers[i]);
                if (!string.IsNullOrWhiteSpace(headerName) && !indexByName.ContainsKey(headerName))
                {
                    indexByName[headerName] = i;
                }
            }

            string nameColumn = ResolveColumnName(indexByName, config.Recipients.NameColumn, "RecipientName", "Name", "Display Name", "Full Name", "Company");
            string emailColumn = ResolveColumnName(indexByName, config.Recipients.EmailColumn, "EmailAddress", "E-mail Address", "Healthmail Email", "Email", "Email Address");
            string activeColumn = ResolveColumnName(indexByName, config.Recipients.ActiveColumn, "Active");
            string matchTermsColumn = ResolveColumnName(indexByName, config.Recipients.MatchTermsColumn, "MatchTerms", "Match Terms", "Aliases", "Alias");

            bool hasActiveColumn = HasColumn(indexByName, activeColumn);
            bool hasExplicitMatchTerms = HasColumn(indexByName, matchTermsColumn);
            if (!hasActiveColumn)
            {
                addIssue("WARN", "ActiveColumn", "No Active column was found. Inactive recipient rows cannot be explicitly distinguished.");
            }

            Dictionary<string, HashSet<string>> aliasOwners = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, HashSet<string>> emailOwners = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            string separator = string.IsNullOrWhiteSpace(config.Recipients.AliasSeparator) ? ";" : config.Recipients.AliasSeparator;

            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                string[] fields = table.Rows[rowIndex];
                int displayRow = rowIndex + 2;
                if (fields == null || fields.Length == 0)
                {
                    continue;
                }

                string activeValue = GetField(fields, indexByName, activeColumn);
                if (!string.IsNullOrWhiteSpace(activeValue))
                {
                    string normalizedActive = activeValue.Trim().ToUpperInvariant();
                    if (normalizedActive == "0" || normalizedActive == "FALSE" || normalizedActive == "NO")
                    {
                        report.InactiveRowCount++;
                        continue;
                    }
                }

                string name = GetField(fields, indexByName, nameColumn);
                string email = GetField(fields, indexByName, emailColumn);
                if (string.IsNullOrWhiteSpace(name))
                {
                    addIssue("ERROR", "MissingName", "Row " + displayRow.ToString(CultureInfo.InvariantCulture) + " does not contain a recipient name.");
                    continue;
                }

                if (string.IsNullOrWhiteSpace(email))
                {
                    addIssue("ERROR", "MissingEmail", "Row " + displayRow.ToString(CultureInfo.InvariantCulture) + " does not contain an email address for '" + name + "'.");
                    continue;
                }

                System.Net.Mail.MailAddress parsedAddress;
                if (!TryParseMailAddress(email, out parsedAddress))
                {
                    addIssue("ERROR", "InvalidEmail", "Row " + displayRow.ToString(CultureInfo.InvariantCulture) + " has an invalid email address for '" + name + "': " + email);
                    continue;
                }

                report.ActiveRecipientCount++;

                HashSet<string> aliasSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                if (hasExplicitMatchTerms)
                {
                    string rawAliases = GetField(fields, indexByName, matchTermsColumn);
                    if (!string.IsNullOrWhiteSpace(rawAliases))
                    {
                        foreach (string alias in rawAliases.Split(new[] { separator }, StringSplitOptions.RemoveEmptyEntries))
                        {
                            AddValue(aliasSet, alias);
                        }
                    }
                }

                AddGeneratedAliases(aliasSet, fields, indexByName, name);

                string normalizedEmail = parsedAddress.Address.Trim().ToUpperInvariant();
                if (!emailOwners.ContainsKey(normalizedEmail))
                {
                    emailOwners[normalizedEmail] = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                }

                emailOwners[normalizedEmail].Add(name);

                foreach (string alias in aliasSet)
                {
                    string normalizedAlias = RecipientSearchText.NormalizeForSearch(alias);
                    if (string.IsNullOrWhiteSpace(normalizedAlias) || normalizedAlias.Length < config.Recipients.MinimumAliasLength)
                    {
                        continue;
                    }

                    if (!aliasOwners.ContainsKey(normalizedAlias))
                    {
                        aliasOwners[normalizedAlias] = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    }

                    aliasOwners[normalizedAlias].Add(name + " <" + parsedAddress.Address + ">");
                }
            }

            foreach (KeyValuePair<string, HashSet<string>> duplicateEmail in emailOwners.Where(entry => entry.Value.Count > 1).OrderBy(entry => entry.Key))
            {
                addIssue(
                    "WARN",
                    "DuplicateEmail",
                    "Multiple active recipients share " + duplicateEmail.Key + ": " + string.Join("; ", duplicateEmail.Value.OrderBy(value => value, StringComparer.OrdinalIgnoreCase).ToArray()));
            }

            foreach (KeyValuePair<string, HashSet<string>> duplicateAlias in aliasOwners.Where(entry => entry.Value.Count > 1).OrderBy(entry => entry.Key).Take(25))
            {
                addIssue(
                    "WARN",
                    "DuplicateAlias",
                    "Alias '" + duplicateAlias.Key + "' matches multiple active recipients: " + string.Join("; ", duplicateAlias.Value.OrderBy(value => value, StringComparer.OrdinalIgnoreCase).ToArray()));
            }

            int suppressedAliasCount = aliasOwners.Count(entry => entry.Value.Count > 1) - report.Issues.Count(issue => string.Equals(issue.Code, "DuplicateAlias", StringComparison.OrdinalIgnoreCase));
            if (suppressedAliasCount > 0)
            {
                addIssue("INFO", "DuplicateAliasSummary", suppressedAliasCount.ToString(CultureInfo.InvariantCulture) + " additional duplicate alias groups were suppressed from the report.");
            }

            if (report.InactiveRowCount > 0)
            {
                addIssue("INFO", "InactiveRows", report.InactiveRowCount.ToString(CultureInfo.InvariantCulture) + " inactive recipient rows were skipped.");
            }

            if (report.ActiveRecipientCount == 0)
            {
                addIssue("ERROR", "NoActiveRecipients", "No active recipient rows were available after validation.");
            }

            return report;
        }

        private sealed class RecipientTableData
        {
            public string[] Headers { get; set; }
            public List<string[]> Rows { get; set; }
        }

        private sealed class RecipientDataSourceSelection
        {
            public string SelectedPath { get; set; }
            public string WarningMessage { get; set; }
        }

        private static RecipientTableData LoadRecipientTable(string recipientPath)
        {
            string extension = Path.GetExtension(recipientPath) ?? string.Empty;
            switch (extension.ToLowerInvariant())
            {
                case ".csv":
                    return LoadRecipientTableFromCsv(recipientPath);
                case ".xlsx":
                case ".xlsm":
                    return LoadRecipientTableFromWorkbook(recipientPath);
                default:
                    throw new NotSupportedException("Unsupported recipient data file type: " + extension);
            }
        }

        private static RecipientTableData LoadRecipientTableFromCsv(string csvPath)
        {
            RecipientTableData table = new RecipientTableData
            {
                Headers = new string[0],
                Rows = new List<string[]>()
            };

            using (TextFieldParser parser = new TextFieldParser(csvPath))
            {
                parser.SetDelimiters(",");
                parser.HasFieldsEnclosedInQuotes = true;

                if (parser.EndOfData)
                {
                    return table;
                }

                table.Headers = parser.ReadFields() ?? new string[0];
                while (!parser.EndOfData)
                {
                    string[] fields = parser.ReadFields();
                    if (fields != null)
                    {
                        table.Rows.Add(fields);
                    }
                }
            }

            return table;
        }

        private static RecipientTableData LoadRecipientTableFromWorkbook(string workbookPath)
        {
            using (FileStream workbookStream = new FileStream(workbookPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (Package package = Package.Open(workbookStream, FileMode.Open, FileAccess.Read))
            {
                Uri workbookUri = new Uri("/xl/workbook.xml", UriKind.Relative);
                if (!package.PartExists(workbookUri))
                {
                    throw new InvalidOperationException("The workbook does not contain /xl/workbook.xml.");
                }

                XDocument workbook = LoadPackageXml(package, workbookUri);
                XElement firstSheet = workbook.Descendants().FirstOrDefault(element => element.Name.LocalName == "sheet");
                if (firstSheet == null)
                {
                    return new RecipientTableData
                    {
                        Headers = new string[0],
                        Rows = new List<string[]>()
                    };
                }

                XAttribute relationshipAttribute = firstSheet.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName == "id");
                if (relationshipAttribute == null || string.IsNullOrWhiteSpace(relationshipAttribute.Value))
                {
                    throw new InvalidOperationException("The workbook does not define a relationship for the first sheet.");
                }

                Uri relationshipsUri = PackUriHelper.GetRelationshipPartUri(workbookUri);
                XDocument relationships = LoadPackageXml(package, relationshipsUri);
                XElement targetRelationship = relationships
                    .Descendants()
                    .FirstOrDefault(element =>
                    {
                        XAttribute idAttribute = element.Attribute("Id");
                        return idAttribute != null && string.Equals(idAttribute.Value, relationshipAttribute.Value, StringComparison.OrdinalIgnoreCase);
                    });

                if (targetRelationship == null)
                {
                    throw new InvalidOperationException("The workbook relationship for the first sheet could not be resolved.");
                }

                XAttribute targetAttribute = targetRelationship.Attribute("Target");
                if (targetAttribute == null || string.IsNullOrWhiteSpace(targetAttribute.Value))
                {
                    throw new InvalidOperationException("The workbook relationship for the first sheet does not contain a target.");
                }

                Uri sheetUri = PackUriHelper.ResolvePartUri(workbookUri, new Uri(targetAttribute.Value, UriKind.Relative));
                XDocument worksheet = LoadPackageXml(package, sheetUri);
                List<string> sharedStrings = LoadSharedStrings(package);
                List<string[]> rows = new List<string[]>();

                foreach (XElement row in worksheet.Descendants().Where(element => element.Name.LocalName == "row"))
                {
                    Dictionary<int, string> valuesByIndex = new Dictionary<int, string>();
                    foreach (XElement cell in row.Elements().Where(element => element.Name.LocalName == "c"))
                    {
                        XAttribute referenceAttribute = cell.Attribute("r");
                        int columnIndex = GetColumnIndex(referenceAttribute != null ? referenceAttribute.Value : null);
                        if (columnIndex < 0)
                        {
                            columnIndex = valuesByIndex.Count;
                        }

                        valuesByIndex[columnIndex] = ReadSpreadsheetCellValue(cell, sharedStrings);
                    }

                    if (valuesByIndex.Count == 0)
                    {
                        continue;
                    }

                    int maxIndex = valuesByIndex.Keys.Max();
                    string[] rowValues = new string[maxIndex + 1];
                    foreach (KeyValuePair<int, string> entry in valuesByIndex)
                    {
                        rowValues[entry.Key] = entry.Value;
                    }

                    rows.Add(rowValues);
                }

                if (rows.Count == 0)
                {
                    return new RecipientTableData
                    {
                        Headers = new string[0],
                        Rows = new List<string[]>()
                    };
                }

                return new RecipientTableData
                {
                    Headers = rows[0],
                    Rows = rows.Skip(1).ToList()
                };
            }
        }

        private static List<string> LoadSharedStrings(Package package)
        {
            Uri sharedStringsUri = new Uri("/xl/sharedStrings.xml", UriKind.Relative);
            if (!package.PartExists(sharedStringsUri))
            {
                return new List<string>();
            }

            XDocument sharedStrings = LoadPackageXml(package, sharedStringsUri);
            return sharedStrings
                .Descendants()
                .Where(element => element.Name.LocalName == "si")
                .Select(ReadSharedStringValue)
                .ToList();
        }

        private static string ReadSharedStringValue(XElement sharedString)
        {
            StringBuilder builder = new StringBuilder();
            foreach (XElement textElement in sharedString.Descendants().Where(element => element.Name.LocalName == "t"))
            {
                builder.Append(textElement.Value);
            }

            return builder.ToString();
        }

        private static string ReadSpreadsheetCellValue(XElement cell, List<string> sharedStrings)
        {
            if (cell == null)
            {
                return string.Empty;
            }

            XAttribute typeAttribute = cell.Attribute("t");
            string cellType = typeAttribute != null ? typeAttribute.Value : string.Empty;

            if (string.Equals(cellType, "inlineStr", StringComparison.OrdinalIgnoreCase))
            {
                return string.Concat(cell.Descendants().Where(element => element.Name.LocalName == "t").Select(element => element.Value));
            }

            XElement valueElement = cell.Elements().FirstOrDefault(element => element.Name.LocalName == "v");
            if (valueElement == null)
            {
                return string.Empty;
            }

            if (string.Equals(cellType, "s", StringComparison.OrdinalIgnoreCase))
            {
                int sharedStringIndex;
                if (int.TryParse(valueElement.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out sharedStringIndex)
                    && sharedStringIndex >= 0
                    && sharedStringIndex < sharedStrings.Count)
                {
                    return sharedStrings[sharedStringIndex];
                }
            }

            return valueElement.Value;
        }

        private static int GetColumnIndex(string cellReference)
        {
            if (string.IsNullOrWhiteSpace(cellReference))
            {
                return -1;
            }

            int columnIndex = 0;
            bool foundLetter = false;
            foreach (char character in cellReference.ToUpperInvariant())
            {
                if (character < 'A' || character > 'Z')
                {
                    break;
                }

                foundLetter = true;
                columnIndex = (columnIndex * 26) + (character - 'A' + 1);
            }

            return foundLetter ? columnIndex - 1 : -1;
        }

        private static bool TryParseMailAddress(string value, out System.Net.Mail.MailAddress address)
        {
            address = null;
            if (string.IsNullOrWhiteSpace(value))
            {
                return false;
            }

            try
            {
                address = new System.Net.Mail.MailAddress(value.Trim());
                return string.Equals(address.Address, value.Trim(), StringComparison.OrdinalIgnoreCase);
            }
            catch (FormatException)
            {
                return false;
            }
        }

        private static XDocument LoadPackageXml(Package package, Uri partUri)
        {
            PackagePart part = package.GetPart(partUri);
            using (Stream stream = part.GetStream(FileMode.Open, FileAccess.Read))
            {
                return XmlUtilities.LoadSafeDocument(stream);
            }
        }

        private static void AddValue(HashSet<string> values, string rawValue)
        {
            string value = NormalizeSearchValue(rawValue);
            if (string.IsNullOrWhiteSpace(value))
            {
                return;
            }

            values.Add(value);
        }

        private static void AddGeneratedAliases(HashSet<string> aliasSet, string[] fields, Dictionary<string, int> indexByName, string recipientName)
        {
            AddValue(aliasSet, recipientName);

            string firstName = GetField(fields, indexByName, "First Name");
            string middleName = GetField(fields, indexByName, "Middle Name");
            string lastName = GetField(fields, indexByName, "Last Name");
            string nameSplit1 = GetField(fields, indexByName, "Name Split 1");
            string nameSplit2 = GetField(fields, indexByName, "Name Split 2");
            string nameSplit3 = GetField(fields, indexByName, "Name Split 3");
            string title = GetFirstField(fields, indexByName, "Title");
            string businessStreet = GetFirstField(fields, indexByName, "Business Street", "Address 1");
            string businessStreet2 = GetFirstField(fields, indexByName, "Business Street 2", "Address2", "Address 2");
            string county = GetFirstField(fields, indexByName, "Business State", "County");
            string id1 = GetFirstField(fields, indexByName, "Government ID Number", "ID 1");
            string id2 = GetFirstField(fields, indexByName, "ID 2");

            AddJoinedAlias(aliasSet, title, firstName, middleName, lastName);
            AddJoinedAlias(aliasSet, firstName, middleName, lastName);
            AddJoinedAlias(aliasSet, firstName, lastName);
            AddJoinedAlias(aliasSet, nameSplit1, nameSplit2, nameSplit3);
            AddJoinedAlias(aliasSet, nameSplit1, nameSplit3);

            AddValue(aliasSet, firstName);
            AddValue(aliasSet, lastName);
            AddValue(aliasSet, nameSplit1);
            AddValue(aliasSet, nameSplit3);

            AddValue(aliasSet, businessStreet);
            AddJoinedAlias(aliasSet, businessStreet, businessStreet2);
            AddJoinedAlias(aliasSet, businessStreet, businessStreet2, county);
            AddValue(aliasSet, id1);
            AddValue(aliasSet, id2);
        }

        private static string GetFirstField(string[] fields, Dictionary<string, int> indexByName, params string[] columnNames)
        {
            foreach (string columnName in columnNames)
            {
                string value = GetField(fields, indexByName, columnName);
                if (!string.IsNullOrWhiteSpace(value))
                {
                    return value;
                }
            }

            return null;
        }

        private static void AddJoinedAlias(HashSet<string> aliasSet, params string[] parts)
        {
            List<string> filtered = new List<string>();
            foreach (string part in parts)
            {
                string value = NormalizeSearchValue(part);
                if (!string.IsNullOrWhiteSpace(value))
                {
                    filtered.Add(value);
                }
            }

            if (filtered.Count == 0)
            {
                return;
            }

            aliasSet.Add(string.Join(" ", filtered.ToArray()));
        }

        private static string NormalizeSearchValue(string value)
        {
            string normalized = Regex.Replace((value ?? string.Empty).Trim(), @"\s+", " ");
            normalized = normalized.Trim('"');
            return Regex.Replace(normalized, @"\s+", " ").Trim();
        }

        private static string ResolveColumnName(Dictionary<string, int> indexByName, string configuredName, params string[] fallbackNames)
        {
            if (!string.IsNullOrWhiteSpace(configuredName) && indexByName.ContainsKey(configuredName))
            {
                return configuredName;
            }

            foreach (string fallbackName in fallbackNames)
            {
                if (!string.IsNullOrWhiteSpace(fallbackName) && indexByName.ContainsKey(fallbackName))
                {
                    return fallbackName;
                }
            }

            return configuredName;
        }

        private static bool HasColumn(Dictionary<string, int> indexByName, string columnName)
        {
            return !string.IsNullOrWhiteSpace(columnName) && indexByName.ContainsKey(columnName);
        }

        private static List<string> BuildSearchColumns(Dictionary<string, int> indexByName, string nameColumn, string emailColumn, string activeColumn, string matchTermsColumn)
        {
            HashSet<string> excluded = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            AddValue(excluded, nameColumn);
            AddValue(excluded, emailColumn);
            AddValue(excluded, activeColumn);
            AddValue(excluded, matchTermsColumn);
            excluded.Add("Anniversary");
            excluded.Add("Birthday");
            excluded.Add("Categories");

            List<string> preferred = new List<string>
            {
                "Business Street",
                "Business Street 2",
                "Address 1",
                "Address2",
                "Address 2",
                "Business Phone",
                "Phone",
                "Business State",
                "County",
                "Job Title",
                "Government ID Number",
                "ID 1",
                "ID 2"
            };

            List<string> columns = new List<string>();
            foreach (string preferredColumn in preferred)
            {
                if (indexByName.ContainsKey(preferredColumn) && !excluded.Contains(preferredColumn))
                {
                    columns.Add(preferredColumn);
                }
            }

            foreach (string columnName in indexByName.Keys.OrderBy(value => value, StringComparer.OrdinalIgnoreCase))
            {
                if (!excluded.Contains(columnName) && !columns.Contains(columnName, StringComparer.OrdinalIgnoreCase))
                {
                    columns.Add(columnName);
                }
            }

            return columns;
        }

        private static string GetField(string[] fields, Dictionary<string, int> indexByName, string columnName)
        {
            if (string.IsNullOrWhiteSpace(columnName))
            {
                return null;
            }

            int index;
            if (!indexByName.TryGetValue(columnName, out index))
            {
                return null;
            }

            if (index < 0 || index >= fields.Length)
            {
                return null;
            }

            return fields[index];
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

        private static RecipientDataSourceSelection ResolveRecipientDataPath(string basePath, string configuredPath, string preferredFilePrefix)
        {
            string resolvedPath = ResolveAbsolutePath(basePath, configuredPath);
            string extension = Path.GetExtension(resolvedPath) ?? string.Empty;
            bool looksLikeFile = string.Equals(extension, ".csv", StringComparison.OrdinalIgnoreCase)
                || string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase)
                || string.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase);
            bool looksLikeDirectory = Directory.Exists(resolvedPath) || !looksLikeFile;
            if (!looksLikeDirectory)
            {
                return new RecipientDataSourceSelection
                {
                    SelectedPath = resolvedPath,
                    WarningMessage = null
                };
            }

            if (!Directory.Exists(resolvedPath))
            {
                throw new DirectoryNotFoundException("Recipient data folder not found: " + resolvedPath);
            }

            List<FileInfo> supportedFiles = Directory
                .EnumerateFiles(resolvedPath, "*.*", System.IO.SearchOption.TopDirectoryOnly)
                .Where(path =>
                {
                    string fileExtension = Path.GetExtension(path) ?? string.Empty;
                    return string.Equals(fileExtension, ".csv", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(fileExtension, ".xlsx", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(fileExtension, ".xlsm", StringComparison.OrdinalIgnoreCase);
                })
                .Select(path => new FileInfo(path))
                .ToList();

            FileInfo newestFile = supportedFiles
                .OrderByDescending(info => info.LastWriteTimeUtc)
                .ThenByDescending(info => info.Name, StringComparer.OrdinalIgnoreCase)
                .FirstOrDefault();

            if (newestFile == null)
            {
                throw new FileNotFoundException("No CSV or Excel recipient files were found in the recipient folder.", resolvedPath);
            }

            string warningMessage = null;
            if (!string.IsNullOrWhiteSpace(preferredFilePrefix))
            {
                FileInfo preferredMatch = supportedFiles
                    .Where(info => info.Name.StartsWith(preferredFilePrefix, StringComparison.OrdinalIgnoreCase))
                    .OrderByDescending(info => info.LastWriteTimeUtc)
                    .ThenByDescending(info => info.Name, StringComparer.OrdinalIgnoreCase)
                    .FirstOrDefault();

                if (preferredMatch != null)
                {
                    newestFile = preferredMatch;
                }
                else
                {
                    warningMessage = "No recipient files starting with '" + preferredFilePrefix + "' were found in " + resolvedPath + ". Falling back to '" + newestFile.Name + "'.";
                }
            }

            return new RecipientDataSourceSelection
            {
                SelectedPath = newestFile.FullName,
                WarningMessage = warningMessage
            };
        }
    }

}
