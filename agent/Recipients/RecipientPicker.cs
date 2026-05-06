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
using System.Threading.Tasks;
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
    internal enum RecipientPickerAction
    {
        ReviewInOutlook,
        SendNow
    }

    internal enum RecipientPickerOutcome
    {
        Completed,
        Cancelled,
        TimedOut
    }

    internal sealed class RecipientPickerResult
    {
        public RecipientRecord SelectedRecipient { get; set; }
        public string AttachmentStem { get; set; }
        public RecipientPickerAction Action { get; set; }
        public string SubjectText { get; set; }
        public string BodyText { get; set; }
        public RecipientPickerOutcome Outcome { get; set; }
    }

    internal sealed class RecipientPickerItem
    {
        public RecipientRecord Recipient { get; set; }
        public string RecipientName { get; set; }
        public string EmailAddress { get; set; }
        public string AliasesText { get; set; }
        public string SearchText { get; set; }
    }

    internal sealed class PreparedPickerJob
    {
        public string ExtractedText { get; set; }
        public Dictionary<string, string> Tokens { get; set; }
        public Task<string> AttachmentPreparationTask { get; set; }
        public string AttachmentName { get; set; }
        public string AttachmentPath { get; set; }
        public string ProcessingDirectory { get; set; }
    }

    internal static class RecipientPicker
    {
        private const double InitialVisibleRecipientRowCount = 4.5;
        private const double PickerEdgePadding = 16;
        private const double PreferredInitialScreenFraction = 0.75;
        private static readonly TimeSpan DefaultInactivityTimeout = TimeSpan.FromMinutes(3);
        private static readonly object ActiveWindowSync = new object();
        private static Window ActiveWindow;
        private static DateTime ActiveWindowLastForegroundRequestUtc = DateTime.MinValue;
        private const int SwShownormal = 1;

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        public static bool BringActiveWindowForward()
        {
            Window window;
            lock (ActiveWindowSync)
            {
                window = ActiveWindow;
            }

            if (window == null)
            {
                return false;
            }

            try
            {
                if (window.Dispatcher.CheckAccess())
                {
                    BringWindowForward(window);
                }
                else
                {
                    window.Dispatcher.BeginInvoke(
                        new Action(delegate { BringWindowForward(window); }),
                        System.Windows.Threading.DispatcherPriority.Send);
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        public static bool HasActiveWindow()
        {
            lock (ActiveWindowSync)
            {
                return ActiveWindow != null;
            }
        }

        public static RecipientPickerResult Show(List<RecipientRecord> recipients, string extractedText, MailSettings mailSettings, Dictionary<string, string> baseTokens, Task<string> attachmentPreparationTask, string brandImagePath, TimeSpan inactivityTimeout)
        {
            PreparedPickerJob preparedJob = new PreparedPickerJob
            {
                ExtractedText = extractedText,
                Tokens = baseTokens,
                AttachmentPreparationTask = attachmentPreparationTask,
                AttachmentName = baseTokens != null && baseTokens.ContainsKey("AttachmentName") ? baseTokens["AttachmentName"] : string.Empty
            };
            TaskCompletionSource<PreparedPickerJob> completion = new TaskCompletionSource<PreparedPickerJob>();
            completion.SetResult(preparedJob);
            return ShowPreparing(recipients, mailSettings, completion.Task, brandImagePath, inactivityTimeout);
        }

        public static RecipientPickerResult ShowPreparing(List<RecipientRecord> recipients, MailSettings mailSettings, Task<PreparedPickerJob> jobPreparationTask, string brandImagePath, TimeSpan inactivityTimeout)
        {
            if (recipients == null || recipients.Count == 0)
            {
                return null;
            }

            List<RecipientPickerItem> items = recipients
                .Select(recipient => new RecipientPickerItem
                {
                    Recipient = recipient,
                    RecipientName = recipient.RecipientName,
                    EmailAddress = recipient.EmailAddress,
                    AliasesText = string.Join("; ", (recipient.SearchTerms ?? recipient.Aliases ?? new List<string>()).Take(6)),
                    SearchText = string.IsNullOrWhiteSpace(recipient.SearchText)
                        ? RecipientSearchText.NormalizeForSearch(recipient.RecipientName + " " + recipient.EmailAddress + " " + string.Join(" ", recipient.SearchTerms ?? recipient.Aliases ?? new List<string>()))
                        : recipient.SearchText
                })
                .OrderBy(item => item.RecipientName, StringComparer.OrdinalIgnoreCase)
                .ThenBy(item => item.EmailAddress, StringComparer.OrdinalIgnoreCase)
                .ToList();

            BitmapImage brandImage = LoadBrandImage(brandImagePath);
            bool allowSendNow = mailSettings != null && mailSettings.IsDirectSendAllowed();
            TimeSpan effectiveInactivityTimeout = inactivityTimeout > TimeSpan.Zero ? inactivityTimeout : DefaultInactivityTimeout;
            bool jobDetailsReady = false;
            bool jobDetailsFailed = false;

            Application application = Application.Current ?? new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
            Window window = new Window
            {
                Title = "Choose Recipient",
                Width = 1120,
                Height = 920,
                WindowStartupLocation = WindowStartupLocation.Manual,
                MinWidth = 920,
                MinHeight = 760,
                ShowInTaskbar = true,
                Topmost = true
            };
            if (brandImage != null)
            {
                window.Icon = brandImage;
            }

            Grid root = new Grid { Margin = new Thickness(16) };
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            window.Content = root;

            Grid contentGrid = new Grid { ClipToBounds = true };
            contentGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            contentGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            contentGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            RowDefinition recipientListRow = new RowDefinition { Height = new GridLength(2, GridUnitType.Star), MinHeight = 112 };
            contentGrid.RowDefinitions.Add(recipientListRow);
            contentGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            contentGrid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star), MinHeight = 128 });
            Grid.SetRow(contentGrid, 0);
            root.Children.Add(contentGrid);

            Border headerBorder = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(245, 248, 252)),
                BorderBrush = new SolidColorBrush(Color.FromRgb(212, 220, 228)),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(10),
                Padding = new Thickness(14),
                Margin = new Thickness(0, 0, 0, 12)
            };
            Grid.SetRow(headerBorder, 0);
            contentGrid.Children.Add(headerBorder);

            Grid headerGrid = new Grid();
            headerGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            headerGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            headerBorder.Child = headerGrid;

            if (brandImage != null)
            {
                Border imageFrame = new Border
                {
                    Width = 128,
                    Height = 128,
                    CornerRadius = new CornerRadius(12),
                    Background = Brushes.White,
                    BorderBrush = new SolidColorBrush(Color.FromRgb(220, 226, 232)),
                    BorderThickness = new Thickness(1),
                    Padding = new Thickness(8),
                    Margin = new Thickness(0, 0, 14, 0)
                };
                Image logo = new Image
                {
                    Source = brandImage,
                    Stretch = Stretch.Uniform
                };
                imageFrame.Child = logo;
                Grid.SetColumn(imageFrame, 0);
                headerGrid.Children.Add(imageFrame);
            }

            StackPanel headerTextPanel = new StackPanel();
            Grid.SetColumn(headerTextPanel, 1);
            headerGrid.Children.Add(headerTextPanel);

            TextBlock heading = new TextBlock
            {
                Text = "Select the pharmacy or clinician who should receive this document.",
                FontSize = 20,
                FontWeight = FontWeights.SemiBold,
                Margin = new Thickness(0, 0, 0, 8),
                TextWrapping = TextWrapping.Wrap
            };
            headerTextPanel.Children.Add(heading);

            TextBlock instructions = new TextBlock
            {
                Text =
                    "1. Search and select the correct pharmacy or clinician.\r\n" +
                    "2. Review the recipient, PDF filename, subject, and message below.\r\n" +
                    (allowSendNow
                        ? "3. Select Send now to send through Outlook, or Review in Outlook to inspect it first.\r\n"
                        : "3. Select Review in Outlook to inspect the message before sending.\r\n") +
                    "For privacy, this window closes automatically after " + FormatCountdown(effectiveInactivityTimeout) + ".",
                TextWrapping = TextWrapping.Wrap,
                Foreground = new SolidColorBrush(Color.FromRgb(58, 66, 74))
            };
            headerTextPanel.Children.Add(instructions);

            TextBlock summary = new TextBlock
            {
                Text = "Preparing document. You can search and select the recipient now.",
                Margin = new Thickness(0, 0, 0, 12),
                TextWrapping = TextWrapping.Wrap
            };
            Grid.SetRow(summary, 1);
            contentGrid.Children.Add(summary);

            Grid searchPanel = new Grid
            {
                Margin = new Thickness(0, 0, 0, 12),
                VerticalAlignment = VerticalAlignment.Center
            };
            searchPanel.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            searchPanel.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            Grid.SetRow(searchPanel, 2);
            contentGrid.Children.Add(searchPanel);

            TextBlock searchLabel = new TextBlock
            {
                Text = "Search:",
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(0, 0, 10, 0),
                FontWeight = FontWeights.Medium
            };
            searchPanel.Children.Add(searchLabel);

            TextBox searchBox = new TextBox
            {
                MinWidth = 320,
                Height = 28,
                TabIndex = 0,
                Padding = new Thickness(8, 3, 8, 3),
                VerticalAlignment = VerticalAlignment.Center,
                VerticalContentAlignment = VerticalAlignment.Center,
                BorderThickness = new Thickness(1),
                BorderBrush = new SolidColorBrush(Color.FromRgb(189, 197, 205)),
                Background = Brushes.White
            };
            System.Windows.Automation.AutomationProperties.SetName(searchBox, "Recipient search");
            FocusManager.SetFocusedElement(window, searchBox);
            bool initialSearchFocusRequested = false;
            ListView listView = null;
            Grid.SetColumn(searchBox, 1);
            searchPanel.Children.Add(searchBox);
            window.SourceInitialized += delegate
            {
                PositionWindowOnPrimaryWorkArea(window);
            };
            window.Loaded += delegate
            {
                FocusSearchBox(searchBox);
            };
            window.ContentRendered += delegate
            {
                ApplyInitialRecipientListHeight(recipientListRow, listView);
                BringWindowForward(window);
                if (!jobDetailsReady && !jobDetailsFailed)
                {
                    window.Topmost = true;
                }

                FocusSearchBox(searchBox);
                window.Dispatcher.BeginInvoke(
                    new Action(delegate
                    {
                        BringWindowForward(window);
                        if (!jobDetailsReady && !jobDetailsFailed)
                        {
                            window.Topmost = true;
                        }

                        FocusSearchBox(searchBox);
                    }),
                    System.Windows.Threading.DispatcherPriority.ApplicationIdle);
            };
            window.Activated += delegate
            {
                if (initialSearchFocusRequested)
                {
                    return;
                }

                initialSearchFocusRequested = true;
                window.Dispatcher.BeginInvoke(
                    new Action(delegate
                    {
                        BringWindowForward(window);
                        FocusSearchBox(searchBox);
                    }),
                    System.Windows.Threading.DispatcherPriority.Input);
            };

            listView = new ListView
            {
                MinHeight = 112
            };
            GridView gridView = new GridView();
            gridView.Columns.Add(new GridViewColumn { Header = "Recipient", DisplayMemberBinding = new System.Windows.Data.Binding("RecipientName"), Width = 260 });
            gridView.Columns.Add(new GridViewColumn { Header = "Email", DisplayMemberBinding = new System.Windows.Data.Binding("EmailAddress"), Width = 260 });
            gridView.Columns.Add(new GridViewColumn { Header = "Aliases", DisplayMemberBinding = new System.Windows.Data.Binding("AliasesText"), Width = 420 });
            listView.View = gridView;
            Grid.SetRow(listView, 3);
            contentGrid.Children.Add(listView);

            GridSplitter editorResizeSplitter = new GridSplitter
            {
                Height = 8,
                HorizontalAlignment = HorizontalAlignment.Stretch,
                VerticalAlignment = VerticalAlignment.Center,
                Background = new SolidColorBrush(Color.FromRgb(214, 222, 230)),
                ShowsPreview = true,
                ResizeDirection = GridResizeDirection.Rows,
                ResizeBehavior = GridResizeBehavior.PreviousAndNext,
                Cursor = Cursors.SizeNS,
                ToolTip = "Drag to resize the recipient list and message details."
            };
            Grid.SetRow(editorResizeSplitter, 4);
            contentGrid.Children.Add(editorResizeSplitter);

            ScrollViewer editorScroll = new ScrollViewer
            {
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                Margin = new Thickness(0, 6, 0, 0)
            };
            Grid.SetRow(editorScroll, 5);
            contentGrid.Children.Add(editorScroll);

            Border editorBorder = new Border
            {
                BorderBrush = new SolidColorBrush(Color.FromRgb(219, 225, 231)),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(10),
                Padding = new Thickness(12)
            };
            editorScroll.Content = editorBorder;

            Grid editorGrid = new Grid();
            editorGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            editorGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            editorGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            editorGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            editorGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            editorBorder.Child = editorGrid;

            TextBlock toLabel = new TextBlock
            {
                Text = "Selected Recipient (read-only):",
                FontWeight = FontWeights.Medium,
                Margin = new Thickness(0, 0, 0, 4)
            };
            Grid.SetRow(toLabel, 0);
            editorGrid.Children.Add(toLabel);

            StackPanel toPanel = new StackPanel
            {
                Margin = new Thickness(0, 0, 0, 10)
            };
            Border toBoxFrame = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(238, 240, 243)),
                BorderBrush = new SolidColorBrush(Color.FromRgb(203, 209, 216)),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(6),
                Padding = new Thickness(10, 8, 10, 8)
            };
            TextBlock toBoxText = new TextBlock
            {
                Text = "No recipient selected yet.",
                Foreground = new SolidColorBrush(Color.FromRgb(104, 111, 118)),
                Opacity = 0.88,
                TextWrapping = TextWrapping.Wrap,
                IsHitTestVisible = false
            };
            toBoxFrame.Child = toBoxText;
            toPanel.Children.Add(toBoxFrame);

            TextBlock toHint = new TextBlock
            {
                Text = "Use the list above to change the recipient.",
                Margin = new Thickness(0, 4, 0, 0),
                Foreground = new SolidColorBrush(Color.FromRgb(122, 128, 135)),
                FontStyle = FontStyles.Italic,
                TextWrapping = TextWrapping.Wrap
            };
            toPanel.Children.Add(toHint);

            Grid.SetRow(toPanel, 1);
            editorGrid.Children.Add(toPanel);

            StackPanel subjectPanel = new StackPanel { Margin = new Thickness(0, 0, 0, 10) };
            Grid.SetRow(subjectPanel, 2);
            editorGrid.Children.Add(subjectPanel);

            TextBlock subjectLabel = new TextBlock
            {
                Text = "Email Subject:",
                FontWeight = FontWeights.Medium,
                Margin = new Thickness(0, 0, 0, 4)
            };
            subjectPanel.Children.Add(subjectLabel);

            TextBox subjectBox = new TextBox
            {
                IsReadOnly = true
            };
            System.Windows.Automation.AutomationProperties.SetName(subjectBox, "Email subject");
            subjectPanel.Children.Add(subjectBox);

            StackPanel attachmentPanel = new StackPanel { Margin = new Thickness(0, 0, 0, 10) };
            Grid.SetRow(attachmentPanel, 3);
            editorGrid.Children.Add(attachmentPanel);

            TextBlock attachmentLabel = new TextBlock
            {
                Text = "Attachment Filename:",
                FontWeight = FontWeights.Medium,
                Margin = new Thickness(0, 0, 0, 4)
            };
            attachmentPanel.Children.Add(attachmentLabel);

            StackPanel attachmentNamePanel = new StackPanel
            {
                Orientation = Orientation.Horizontal
            };
            attachmentPanel.Children.Add(attachmentNamePanel);

            TextBox attachmentNameBox = new TextBox
            {
                MinWidth = 320
            };
            attachmentNamePanel.Children.Add(attachmentNameBox);

            TextBlock attachmentSuffix = new TextBlock
            {
                Text = ".pdf",
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(8, 0, 0, 0),
                Foreground = new SolidColorBrush(Color.FromRgb(86, 95, 104)),
                FontWeight = FontWeights.Medium
            };
            attachmentNamePanel.Children.Add(attachmentSuffix);

            TextBlock attachmentHint = new TextBlock
            {
                Text = "The PDF extension is added automatically.",
                Margin = new Thickness(0, 4, 0, 0),
                Foreground = new SolidColorBrush(Color.FromRgb(86, 95, 104)),
                TextWrapping = TextWrapping.Wrap
            };
            attachmentPanel.Children.Add(attachmentHint);

            TextBlock attachmentStatus = new TextBlock
            {
                Margin = new Thickness(0, 4, 0, 0),
                TextWrapping = TextWrapping.Wrap,
                FontStyle = FontStyles.Italic
            };
            attachmentPanel.Children.Add(attachmentStatus);

            ProgressBar preparationProgress = new ProgressBar
            {
                Height = 10,
                Margin = new Thickness(0, 8, 0, 0),
                IsIndeterminate = true,
                Minimum = 0,
                Maximum = 100
            };
            System.Windows.Automation.AutomationProperties.SetName(preparationProgress, "Document preparation progress");
            attachmentPanel.Children.Add(preparationProgress);

            TextBlock inactivityStatus = new TextBlock
            {
                Margin = new Thickness(0, 4, 0, 0),
                TextWrapping = TextWrapping.Wrap,
                FontStyle = FontStyles.Italic,
                Foreground = new SolidColorBrush(Color.FromRgb(86, 95, 104))
            };
            attachmentPanel.Children.Add(inactivityStatus);

            StackPanel bodyPanel = new StackPanel();
            Grid.SetRow(bodyPanel, 4);
            editorGrid.Children.Add(bodyPanel);

            TextBlock bodyLabel = new TextBlock
            {
                Text = "Email Message:",
                FontWeight = FontWeights.Medium,
                Margin = new Thickness(0, 0, 0, 4)
            };
            bodyPanel.Children.Add(bodyLabel);

            TextBox bodyBox = new TextBox
            {
                AcceptsReturn = true,
                IsReadOnly = true,
                TextWrapping = TextWrapping.Wrap,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                MinHeight = 140
            };
            System.Windows.Automation.AutomationProperties.SetName(bodyBox, "Email message");
            bodyPanel.Children.Add(bodyBox);

            StackPanel buttonPanel = new StackPanel
            {
                Margin = new Thickness(0, 12, 0, 0),
                Orientation = Orientation.Horizontal,
                HorizontalAlignment = HorizontalAlignment.Right
            };
            Grid.SetRow(buttonPanel, 1);
            root.Children.Add(buttonPanel);

            Button cancelButton = new Button
            {
                Content = "Cancel",
                MinWidth = 120,
                Margin = new Thickness(0, 0, 8, 0),
                IsCancel = true
            };
            buttonPanel.Children.Add(cancelButton);

            Button reviewInOutlookButton = new Button
            {
                Content = "Review in Outlook",
                MinWidth = 130,
                Margin = new Thickness(0, 0, 8, 0),
                IsEnabled = false
            };
            buttonPanel.Children.Add(reviewInOutlookButton);

            Button sendNowButton = new Button
            {
                Content = "Send now",
                MinWidth = 110,
                IsDefault = allowSendNow,
                IsEnabled = false,
                Visibility = allowSendNow ? Visibility.Visible : Visibility.Collapsed
            };
            buttonPanel.Children.Add(sendNowButton);

            Dictionary<string, string> currentTokens = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            Task<string> currentAttachmentPreparationTask = null;
            string subjectTemplate = string.IsNullOrWhiteSpace(mailSettings != null ? mailSettings.SubjectTemplate : null) ? "MN-CMS - {SenderFacilitySubjectSegment}Electronically transmitted Rx" : mailSettings.SubjectTemplate;
            string bodyTemplate = string.IsNullOrWhiteSpace(mailSettings != null ? mailSettings.BodyTemplate : null) ? "Hi,\r\n\r\nPlease see the attached electronically transmitted prescription.\r\n{PatientNameLine}{SenderNameLine}{SenderFacilityLine}{SenderPhoneLine}\r\nKind regards,\r\nMN-CMS" : mailSettings.BodyTemplate;
            string initialAttachmentName = string.Empty;
            string initialAttachmentStem = string.IsNullOrWhiteSpace(initialAttachmentName) ? "Rx-" + DateTimeOffset.Now.ToString("yyyyMMdd-HHmmss") : Path.GetFileNameWithoutExtension(initialAttachmentName);
            bool isUpdatingEditors = false;
            bool subjectDirty = false;
            bool bodyDirty = false;
            bool attachmentNameDirty = false;
            RecipientPickerResult result = null;
            DateTime openedUtc = DateTime.UtcNow;

            Action refreshActionButtons = () =>
            {
                bool hasSelection = listView.SelectedItem is RecipientPickerItem;
                bool attachmentReady = jobDetailsReady && IsAttachmentReady(currentAttachmentPreparationTask);
                bool attachmentFailed = jobDetailsFailed || IsAttachmentFailed(currentAttachmentPreparationTask);
                reviewInOutlookButton.IsEnabled = hasSelection && attachmentReady;
                sendNowButton.IsEnabled = allowSendNow && hasSelection && attachmentReady;
                preparationProgress.Visibility = attachmentReady || attachmentFailed ? Visibility.Collapsed : Visibility.Visible;

                if (jobDetailsFailed)
                {
                    attachmentStatus.Text = "The document details could not be prepared. Cancel this job and review the printRxer log.";
                    attachmentStatus.Foreground = new SolidColorBrush(Color.FromRgb(160, 35, 35));
                }
                else if (!jobDetailsReady)
                {
                    attachmentStatus.Text = "Preparing document. You can search and choose the recipient while this finishes.";
                    attachmentStatus.Foreground = new SolidColorBrush(Color.FromRgb(86, 95, 104));
                }
                else if (attachmentFailed)
                {
                    attachmentStatus.Text = "The PDF attachment could not be prepared. Cancel this job and review the printRxer log.";
                    attachmentStatus.Foreground = new SolidColorBrush(Color.FromRgb(160, 35, 35));
                }
                else if (attachmentReady)
                {
                    attachmentStatus.Text = "PDF attachment ready.";
                    attachmentStatus.Foreground = new SolidColorBrush(Color.FromRgb(42, 109, 65));
                }
                else
                {
                    attachmentStatus.Text = "Preparing PDF attachment. You can search and choose the recipient while this finishes.";
                    attachmentStatus.Foreground = new SolidColorBrush(Color.FromRgb(86, 95, 104));
                }
            };

            Action refreshInactivityStatus = () =>
            {
                TimeSpan remaining = effectiveInactivityTimeout - (DateTime.UtcNow - openedUtc);
                if (remaining < TimeSpan.Zero)
                {
                    remaining = TimeSpan.Zero;
                }

                if (remaining <= TimeSpan.FromSeconds(30))
                {
                    inactivityStatus.Text = "For privacy, this window will close in " + FormatCountdown(remaining) + ".";
                    inactivityStatus.Foreground = new SolidColorBrush(Color.FromRgb(160, 90, 18));
                }
                else
                {
                    inactivityStatus.Text = "For privacy, this window closes after " + FormatCountdown(effectiveInactivityTimeout) + ".";
                    inactivityStatus.Foreground = new SolidColorBrush(Color.FromRgb(86, 95, 104));
                }
            };

            System.Windows.Threading.DispatcherTimer attachmentStatusTimer = new System.Windows.Threading.DispatcherTimer();
            attachmentStatusTimer.Interval = TimeSpan.FromMilliseconds(250);
            attachmentStatusTimer.Tick += delegate { refreshActionButtons(); };
            attachmentStatusTimer.Start();

            System.Windows.Threading.DispatcherTimer foregroundTimer = new System.Windows.Threading.DispatcherTimer();
            foregroundTimer.Interval = TimeSpan.FromSeconds(1);
            foregroundTimer.Tick += delegate
            {
                if (jobDetailsReady || jobDetailsFailed)
                {
                    window.Topmost = false;
                    foregroundTimer.Stop();
                    return;
                }

                try
                {
                    if (window.IsVisible)
                    {
                        window.Topmost = true;
                        window.Activate();
                    }
                }
                catch
                {
                }
            };
            foregroundTimer.Start();

            System.Windows.Threading.DispatcherTimer inactivityTimer = new System.Windows.Threading.DispatcherTimer();
            inactivityTimer.Interval = TimeSpan.FromSeconds(1);
            inactivityTimer.Tick += delegate
            {
                TimeSpan remaining = effectiveInactivityTimeout - (DateTime.UtcNow - openedUtc);
                if (remaining <= TimeSpan.Zero)
                {
                    inactivityTimer.Stop();
                    result = new RecipientPickerResult
                    {
                        Outcome = RecipientPickerOutcome.TimedOut
                    };
                    window.DialogResult = false;
                    window.Close();
                    return;
                }

                refreshInactivityStatus();
            };
            inactivityTimer.Start();

            window.Closed += delegate
            {
                if (attachmentStatusTimer != null)
                {
                    attachmentStatusTimer.Stop();
                }

                foregroundTimer.Stop();
                inactivityTimer.Stop();
            };
            window.Closing += delegate
            {
                if (result == null)
                {
                    result = new RecipientPickerResult
                    {
                        Outcome = RecipientPickerOutcome.Cancelled
                    };
                }
            };
            Func<RecipientPickerItem, Dictionary<string, string>> buildPreviewTokens = selected =>
            {
                Dictionary<string, string> previewTokens = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                if (currentTokens != null)
                {
                    foreach (KeyValuePair<string, string> pair in currentTokens)
                    {
                        previewTokens[pair.Key] = pair.Value;
                    }
                }

                if (selected != null)
                {
                    previewTokens["RecipientName"] = selected.RecipientName;
                    previewTokens["RecipientEmail"] = selected.EmailAddress;
                }

                string attachmentStem = (attachmentNameBox.Text ?? string.Empty).Trim();
                if (string.IsNullOrWhiteSpace(attachmentStem))
                {
                    attachmentStem = initialAttachmentStem;
                }

                previewTokens["AttachmentName"] = attachmentStem + ".pdf";

                return previewTokens;
            };

            Action refreshEditorPreview = () =>
            {
                RecipientPickerItem selected = listView.SelectedItem as RecipientPickerItem;
                Dictionary<string, string> previewTokens = buildPreviewTokens(selected);
                isUpdatingEditors = true;
                try
                {
                    toBoxText.Text = selected == null ? "No recipient selected yet." : (selected.RecipientName + " <" + selected.EmailAddress + ">");
                    if (!jobDetailsReady)
                    {
                        subjectBox.Text = string.Empty;
                        bodyBox.Text = string.Empty;
                        return;
                    }

                    if (!subjectDirty)
                    {
                        subjectBox.Text = ExpandTemplate(subjectTemplate, previewTokens);
                    }

                    if (!bodyDirty)
                    {
                        bodyBox.Text = ExpandTemplate(bodyTemplate, previewTokens);
                    }
                }
                finally
                {
                    isUpdatingEditors = false;
                }
            };

            Action refreshList = () =>
            {
                string query = RecipientSearchText.NormalizeForSearch(searchBox.Text);
                IEnumerable<RecipientPickerItem> filtered = items;
                RecipientPickerItem currentSelection = listView.SelectedItem as RecipientPickerItem;
                string currentSelectionEmail = currentSelection != null ? currentSelection.EmailAddress : string.Empty;
                if (!string.IsNullOrWhiteSpace(query))
                {
                    string[] terms = query.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                    filtered = filtered
                        .Select(item => new
                        {
                            Item = item,
                            Score = GetQueryScore(item, terms)
                        })
                        .Where(entry => entry.Score > 0)
                        .OrderByDescending(entry => entry.Score)
                        .ThenBy(entry => entry.Item.RecipientName, StringComparer.OrdinalIgnoreCase)
                        .ThenBy(entry => entry.Item.EmailAddress, StringComparer.OrdinalIgnoreCase)
                        .Select(entry => entry.Item);
                }

                List<RecipientPickerItem> filteredItems = filtered.ToList();
                listView.ItemsSource = filteredItems;

                RecipientPickerItem restoredSelection = filteredItems.FirstOrDefault(item =>
                    !string.IsNullOrWhiteSpace(currentSelectionEmail) &&
                    string.Equals(item.EmailAddress, currentSelectionEmail, StringComparison.OrdinalIgnoreCase));

                if (restoredSelection != null)
                {
                    listView.SelectedItem = restoredSelection;
                }
                else
                {
                    listView.SelectedIndex = -1;
                    refreshActionButtons();
                    refreshEditorPreview();
                }
            };

            Action<RecipientPickerAction> completeSelection = action =>
            {
                RecipientPickerItem selected = listView.SelectedItem as RecipientPickerItem;
                if (selected == null)
                {
                    return;
                }
                if (!jobDetailsReady || !IsAttachmentReady(currentAttachmentPreparationTask))
                {
                    refreshActionButtons();
                    return;
                }

                result = new RecipientPickerResult
                {
                    SelectedRecipient = selected.Recipient,
                    AttachmentStem = attachmentNameBox.Text,
                    Action = action,
                    SubjectText = subjectBox.Text,
                    BodyText = bodyBox.Text,
                    Outcome = RecipientPickerOutcome.Completed
                };

                inactivityTimer.Stop();
                window.DialogResult = true;
                window.Close();
            };

            searchBox.TextChanged += delegate { refreshList(); };
            attachmentNameBox.TextChanged += delegate
            {
                if (!isUpdatingEditors)
                {
                    attachmentNameDirty = true;
                    refreshEditorPreview();
                }
            };
            subjectBox.TextChanged += delegate
            {
                if (!isUpdatingEditors)
                {
                    subjectDirty = true;
                }
            };
            bodyBox.TextChanged += delegate
            {
                if (!isUpdatingEditors)
                {
                    bodyDirty = true;
                }
            };
            listView.SelectionChanged += delegate
            {
                refreshActionButtons();
                refreshEditorPreview();
            };
            listView.MouseDoubleClick += delegate(object sender, MouseButtonEventArgs args)
            {
                if (listView.SelectedItem is RecipientPickerItem && jobDetailsReady && IsAttachmentReady(currentAttachmentPreparationTask))
                {
                    completeSelection(allowSendNow ? RecipientPickerAction.SendNow : RecipientPickerAction.ReviewInOutlook);
                }
            };
            reviewInOutlookButton.Click += delegate { completeSelection(RecipientPickerAction.ReviewInOutlook); };
            sendNowButton.Click += delegate { completeSelection(RecipientPickerAction.SendNow); };
            cancelButton.Click += delegate
            {
                window.DialogResult = false;
                window.Close();
            };

            isUpdatingEditors = true;
            try
            {
                subjectBox.Text = string.Empty;
                bodyBox.Text = string.Empty;
                attachmentNameBox.Text = initialAttachmentStem;
                subjectDirty = false;
                bodyDirty = false;
                attachmentNameDirty = false;
            }
            finally
            {
                isUpdatingEditors = false;
            }
            refreshList();
            refreshActionButtons();
            refreshInactivityStatus();
            if (jobPreparationTask != null)
            {
                jobPreparationTask.ContinueWith(delegate(Task<PreparedPickerJob> completedTask)
                {
                    window.Dispatcher.BeginInvoke(new Action(delegate
                    {
                        if (completedTask.IsFaulted || completedTask.IsCanceled)
                        {
                            jobDetailsFailed = true;
                            summary.Text = "Document details could not be prepared.";
                            refreshActionButtons();
                            if (result == null)
                            {
                                result = new RecipientPickerResult
                                {
                                    Outcome = RecipientPickerOutcome.Cancelled
                                };
                            }

                            window.Close();
                            return;
                        }

                        PreparedPickerJob preparedJob = completedTask.Result;
                        if (preparedJob == null)
                        {
                            jobDetailsFailed = true;
                            summary.Text = "Document details could not be prepared.";
                            refreshActionButtons();
                            if (result == null)
                            {
                                result = new RecipientPickerResult
                                {
                                    Outcome = RecipientPickerOutcome.Cancelled
                                };
                            }

                            window.Close();
                            return;
                        }

                        currentTokens = preparedJob.Tokens ?? new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                        currentAttachmentPreparationTask = preparedJob.AttachmentPreparationTask;
                        jobDetailsReady = true;
                        subjectBox.IsReadOnly = false;
                        bodyBox.IsReadOnly = false;
                        window.Topmost = false;
                        summary.Text = BuildSummaryText(preparedJob.ExtractedText);
                        if (string.IsNullOrWhiteSpace(summary.Text))
                        {
                            summary.Text = "Document details prepared.";
                        }

                        if (!attachmentNameDirty)
                        {
                            string preparedAttachmentName = preparedJob.AttachmentName;
                            if (string.IsNullOrWhiteSpace(preparedAttachmentName) && currentTokens.ContainsKey("AttachmentName"))
                            {
                                preparedAttachmentName = currentTokens["AttachmentName"];
                            }

                            if (!string.IsNullOrWhiteSpace(preparedAttachmentName))
                            {
                                isUpdatingEditors = true;
                                try
                                {
                                    attachmentNameBox.Text = Path.GetFileNameWithoutExtension(preparedAttachmentName);
                                    attachmentNameDirty = false;
                                }
                                finally
                                {
                                    isUpdatingEditors = false;
                                }
                            }
                        }

                        refreshEditorPreview();
                        refreshActionButtons();
                    }));
                });
            }
            PositionWindowOnPrimaryWorkArea(window);
            SetActiveWindow(window);
            Exception pickerWindowFailure = null;
            System.Windows.Threading.DispatcherUnhandledExceptionEventHandler pickerExceptionHandler = delegate(object sender, System.Windows.Threading.DispatcherUnhandledExceptionEventArgs args)
            {
                System.ComponentModel.Win32Exception win32Exception = args.Exception as System.ComponentModel.Win32Exception;
                if (win32Exception == null)
                {
                    return;
                }

                pickerWindowFailure = win32Exception;
                args.Handled = true;
                if (result == null)
                {
                    result = new RecipientPickerResult
                    {
                        Outcome = RecipientPickerOutcome.Cancelled
                    };
                }

                try
                {
                    if (window.IsVisible)
                    {
                        window.Close();
                    }
                }
                catch
                {
                }
            };
            application.DispatcherUnhandledException += pickerExceptionHandler;
            try
            {
                window.ShowDialog();
            }
            finally
            {
                application.DispatcherUnhandledException -= pickerExceptionHandler;
                ClearActiveWindow(window);
                ReleaseWindowContent(window, listView);
                RequestPeriodicMemoryCleanup();
            }

            if (pickerWindowFailure != null)
            {
                throw new InvalidOperationException("Recipient picker UI failed to open.", pickerWindowFailure);
            }

            return result;
        }

        private static bool IsAttachmentReady(Task<string> attachmentPreparationTask)
        {
            return attachmentPreparationTask == null ||
                attachmentPreparationTask.IsCompleted && !attachmentPreparationTask.IsFaulted && !attachmentPreparationTask.IsCanceled;
        }

        private static bool IsAttachmentFailed(Task<string> attachmentPreparationTask)
        {
            return attachmentPreparationTask != null && (attachmentPreparationTask.IsFaulted || attachmentPreparationTask.IsCanceled);
        }

        private static string FormatCountdown(TimeSpan value)
        {
            if (value < TimeSpan.Zero)
            {
                value = TimeSpan.Zero;
            }

            int totalMinutes = (int)value.TotalMinutes;
            int seconds = value.Seconds;
            return totalMinutes.ToString("00", CultureInfo.InvariantCulture) + ":" + seconds.ToString("00", CultureInfo.InvariantCulture);
        }

        private static void SetActiveWindow(Window window)
        {
            lock (ActiveWindowSync)
            {
                ActiveWindow = window;
                ActiveWindowLastForegroundRequestUtc = DateTime.MinValue;
            }
        }

        private static void ClearActiveWindow(Window window)
        {
            lock (ActiveWindowSync)
            {
                if (object.ReferenceEquals(ActiveWindow, window))
                {
                    ActiveWindow = null;
                }
            }
        }

        private static void ReleaseWindowContent(Window window, ListView listView)
        {
            try
            {
                if (listView != null)
                {
                    listView.ItemsSource = null;
                }

                if (window != null)
                {
                    window.Icon = null;
                    window.Content = null;
                }
            }
            catch
            {
            }
        }

        private static void RequestPeriodicMemoryCleanup()
        {
            try
            {
                // WPF retains sizeable layout and rendering objects after repeated dialogs.
                // Picker closure is not the hot path, so collect here to reduce
                // desktop resource pressure on shared clinic machines.
                GC.Collect(GC.MaxGeneration, GCCollectionMode.Forced, true);
                GC.WaitForPendingFinalizers();
                GC.Collect(GC.MaxGeneration, GCCollectionMode.Forced, true);
            }
            catch
            {
            }
        }

        private static void BringWindowForward(Window window)
        {
            if (window == null)
            {
                return;
            }

            try
            {
                DateTime now = DateTime.UtcNow;
                lock (ActiveWindowSync)
                {
                    if (now - ActiveWindowLastForegroundRequestUtc < TimeSpan.FromSeconds(2))
                    {
                        return;
                    }

                ActiveWindowLastForegroundRequestUtc = now;
            }

                if (window.WindowState == WindowState.Minimized)
                {
                    window.WindowState = WindowState.Normal;
                }

                window.Show();
                window.Topmost = true;
                window.Activate();
                IntPtr handle = new System.Windows.Interop.WindowInteropHelper(window).Handle;
                if (handle != IntPtr.Zero)
                {
                    ShowWindow(handle, SwShownormal);
                    SetForegroundWindow(handle);
                }

                window.Topmost = false;
                window.Activate();
            }
            catch
            {
            }
        }

        private static void PositionWindowOnPrimaryWorkArea(Window window)
        {
            if (window == null)
            {
                return;
            }

            try
            {
                Rect workArea = SystemParameters.WorkArea;

                double minimumWidth = Math.Min(window.MinWidth, workArea.Width);
                double preferredZoneWidth = Math.Max(0, Math.Floor(workArea.Width * PreferredInitialScreenFraction) - PickerEdgePadding);
                double maximumInitialWidth = preferredZoneWidth >= minimumWidth
                    ? preferredZoneWidth
                    : Math.Max(minimumWidth, workArea.Width - PickerEdgePadding);

                double targetWidth = Math.Min(window.Width, maximumInitialWidth);
                double targetHeight = Math.Min(window.Height, workArea.Height);
                targetWidth = Math.Max(targetWidth, minimumWidth);
                targetHeight = Math.Max(targetHeight, Math.Min(window.MinHeight, workArea.Height));

                window.Width = targetWidth;
                window.Height = targetHeight;
                window.MaxWidth = workArea.Width;
                window.MaxHeight = workArea.Height;
                double maxLeft = workArea.Right - targetWidth;
                double preferredLeft = workArea.Left + Math.Max(0, Math.Min(PickerEdgePadding, Math.Max(0, maxLeft - workArea.Left)));

                window.Left = Math.Min(preferredLeft, maxLeft);
                window.Top = workArea.Top + Math.Max(0, (workArea.Height - targetHeight) / 2.0);
            }
            catch
            {
            }
        }

        private static void ApplyInitialRecipientListHeight(RowDefinition recipientListRow, ListView listView)
        {
            if (recipientListRow == null || listView == null)
            {
                return;
            }

            try
            {
                listView.UpdateLayout();

                ListViewItem firstItem = listView.ItemContainerGenerator.ContainerFromIndex(0) as ListViewItem;
                if (firstItem == null || firstItem.ActualHeight <= 1)
                {
                    listView.Dispatcher.BeginInvoke(
                        new Action(delegate { ApplyInitialRecipientListHeight(recipientListRow, listView); }),
                        System.Windows.Threading.DispatcherPriority.ContextIdle);
                    return;
                }

                GridViewHeaderRowPresenter headerRow = FindVisualDescendant<GridViewHeaderRowPresenter>(listView);
                double headerHeight = headerRow != null && headerRow.ActualHeight > 1 ? headerRow.ActualHeight : 24;
                double rowHeight = firstItem.ActualHeight;
                double targetHeight = Math.Ceiling(headerHeight + (rowHeight * InitialVisibleRecipientRowCount) + 4);
                targetHeight = Math.Max(targetHeight, listView.MinHeight);
                recipientListRow.Height = new GridLength(targetHeight);
            }
            catch
            {
            }
        }

        private static void FocusSearchBox(TextBox searchBox)
        {
            if (searchBox == null)
            {
                return;
            }

            try
            {
                searchBox.Focus();
                Keyboard.Focus(searchBox);
                FocusManager.SetFocusedElement(Window.GetWindow(searchBox), searchBox);
                searchBox.CaretIndex = searchBox.Text == null ? 0 : searchBox.Text.Length;
            }
            catch
            {
            }
        }

        private static T FindVisualDescendant<T>(DependencyObject root) where T : DependencyObject
        {
            if (root == null)
            {
                return null;
            }

            int childCount = VisualTreeHelper.GetChildrenCount(root);
            for (int index = 0; index < childCount; index++)
            {
                DependencyObject child = VisualTreeHelper.GetChild(root, index);
                T typedChild = child as T;
                if (typedChild != null)
                {
                    return typedChild;
                }

                T nestedMatch = FindVisualDescendant<T>(child);
                if (nestedMatch != null)
                {
                    return nestedMatch;
                }
            }

            return null;
        }

        private static string ExpandTemplate(string template, Dictionary<string, string> tokens)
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

        private static BitmapImage LoadBrandImage(string brandImagePath)
        {
            if (string.IsNullOrWhiteSpace(brandImagePath) || !File.Exists(brandImagePath))
            {
                return null;
            }

            try
            {
                BitmapImage image = new BitmapImage();
                image.BeginInit();
                image.CacheOption = BitmapCacheOption.OnLoad;
                image.UriSource = new Uri(brandImagePath, UriKind.Absolute);
                image.EndInit();
                image.Freeze();
                return image;
            }
            catch
            {
                return null;
            }
        }

        private static string BuildSummaryText(string extractedText)
        {
            StringBuilder builder = new StringBuilder();
            string preview = string.Join(" | ",
                (extractedText ?? string.Empty)
                    .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(line => line.Trim())
                    .Where(line => !string.IsNullOrWhiteSpace(line))
                    .Take(3)
                    .ToArray());

            if (!string.IsNullOrWhiteSpace(preview))
            {
                builder.Append("Preview: ");
                builder.Append(preview);
            }

            return builder.ToString();
        }

        private static int GetQueryScore(RecipientPickerItem item, string[] terms)
        {
            if (terms == null || terms.Length == 0)
            {
                return 1;
            }

            int score = 0;
            foreach (string term in terms)
            {
                if (item.SearchText.Contains(term))
                {
                    score += 100 + term.Length;
                }
                else
                {
                    return 0;
                }
            }

            if (item.SearchText.StartsWith(string.Join(" ", terms), StringComparison.OrdinalIgnoreCase))
            {
                score += 50;
            }

            return score;
        }
    }

}
