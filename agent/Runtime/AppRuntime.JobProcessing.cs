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
    internal sealed partial class AppRuntime
    {
        private void ProcessSingleJob(string incomingJobDirectory)
        {
            string jobId = Path.GetFileName(incomingJobDirectory);
            List<RecipientRecord> recipientsForJob = GetRecipientSnapshot();
            DateTime incomingLastWriteTimeUtc = Directory.GetLastWriteTimeUtc(incomingJobDirectory);
            bool requiresRecoveryReview = ConsumeRecoveredJob(jobId) || incomingLastWriteTimeUtc < _sessionStartedUtc.AddSeconds(-5);
            string processingDirectory = Path.Combine(_paths.Processing, jobId);
            if (Directory.Exists(processingDirectory))
            {
                processingDirectory = processingDirectory + "-" + RandomNameUtilities.CreateHexSuffix(2);
            }

            Directory.Move(incomingJobDirectory, processingDirectory);
            string archiveDirectory = null;
            SenderDetails senderDetails = null;
            PrescriptionDetails prescriptionDetails = null;
            Task<string> attachmentPreparationTask = null;
            Task<PreparedPickerJob> pickerPreparationTask = null;

            try
            {
                string xpsPath = Directory.GetFiles(processingDirectory, "*.xps").Concat(Directory.GetFiles(processingDirectory, "*.oxps")).FirstOrDefault();
                if (string.IsNullOrWhiteSpace(xpsPath))
                {
                    throw new InvalidOperationException("No XPS or OXPS file was found in " + processingDirectory);
                }

                ValidateCommittedJobInput(processingDirectory, xpsPath);
                long expectedWriteBytes = Math.Max(new FileInfo(xpsPath).Length * 3L, 8L * 1024L * 1024L);
                EnsureMinimumFreeDiskSpace(expectedWriteBytes);

                Dictionary<string, string> initialTokens = CreateBaseTokens(jobId, _config.Printer.Name);
                pickerPreparationTask = StartPickerPreparationAsync(processingDirectory, xpsPath, initialTokens);

                Dictionary<string, object> metadata = CreateInitialPickerMetadata(jobId, Path.GetFileName(xpsPath), string.Empty, requiresRecoveryReview);
                MergeJobOriginMetadata(metadata, LoadJobMetadata(processingDirectory));
                metadata["Status"] = "PickerRequired";
                metadata["AttachmentPreparation"] = "Background";
                metadata["DocumentPreparation"] = "Background";
                metadata["SelectionWindowTimeoutSeconds"] = _config.Processing.PickerInactivityTimeoutSeconds;

                OutlookResult reviewResult = null;
                string unmatchedMode = string.IsNullOrWhiteSpace(_config.Mail.UnmatchedMode) ? "Picker" : _config.Mail.UnmatchedMode;
                RecipientPickerResult pickerResult = null;
                if (!string.Equals(unmatchedMode, "Archive", StringComparison.OrdinalIgnoreCase))
                {
                    try
                    {
                        string pickerBrandImagePath = ResolvePickerBrandImagePath();
                        pickerResult = RecipientPicker.ShowPreparing(
                            recipientsForJob,
                            _config.Mail,
                            pickerPreparationTask,
                            pickerBrandImagePath,
                            TimeSpan.FromSeconds(_config.Processing.PickerInactivityTimeoutSeconds));

                        PreparedPickerJob preparedJob = CompletePickerPreparation(pickerPreparationTask);
                        Dictionary<string, string> tokens = preparedJob.Tokens ?? initialTokens;
                        attachmentPreparationTask = preparedJob.AttachmentPreparationTask;
                        string attachmentPath = CompleteAttachmentPathFromPreparation(preparedJob);
                        metadata["AttachmentFile"] = Path.GetFileName(attachmentPath);
                        metadata["DocumentPreparationCompletedAt"] = DateTimeOffset.Now.ToString("o");
                        senderDetails = SenderDetailsExtractor.Extract(preparedJob.ExtractedText);
                        prescriptionDetails = PrescriptionDetailsExtractor.Extract(preparedJob.ExtractedText);

                        if (pickerResult != null)
                        {
                            metadata["SelectionWindowOutcome"] = pickerResult.Outcome.ToString();
                            if (pickerResult.Outcome == RecipientPickerOutcome.TimedOut)
                            {
                                metadata["SelectionWindowTimedOut"] = true;
                                metadata["SelectionWindowTimedOutAt"] = DateTimeOffset.Now.ToString("o");
                            }
                        }

                        if (pickerResult != null && pickerResult.SelectedRecipient != null)
                        {
                            tokens["RecipientName"] = pickerResult.SelectedRecipient.RecipientName;
                            tokens["RecipientEmail"] = pickerResult.SelectedRecipient.EmailAddress;
                            attachmentPath = CompleteAttachmentPreparation(attachmentPreparationTask);
                            attachmentPath = ApplyManualAttachmentName(attachmentPath, pickerResult.AttachmentStem, tokens);
                            tokens["AttachmentName"] = Path.GetFileName(attachmentPath);

                            bool sendNow = pickerResult.Action == RecipientPickerAction.SendNow && _config.Mail.IsDirectSendAllowed();
                            MailSettings effectiveSettings = CloneMailSettings(_config.Mail);
                            effectiveSettings.RecipientOverride = pickerResult.SelectedRecipient.EmailAddress;
                            effectiveSettings.SendMode = sendNow ? "Send" : "Display";
                            effectiveSettings.SubjectTemplate = string.IsNullOrWhiteSpace(pickerResult.SubjectText) ? effectiveSettings.SubjectTemplate : pickerResult.SubjectText;
                            effectiveSettings.BodyTemplate = string.IsNullOrWhiteSpace(pickerResult.BodyText) ? effectiveSettings.BodyTemplate : pickerResult.BodyText;
                            reviewResult = OutlookMailer.Compose(effectiveSettings, attachmentPath, tokens, pickerResult.SelectedRecipient.EmailAddress);
                            metadata["ManualSelectionRecipient"] = pickerResult.SelectedRecipient.RecipientName;
                            metadata["ManualSelectionEmail"] = pickerResult.SelectedRecipient.EmailAddress;
                            metadata["ManualSelectionAction"] = sendNow ? "SendNow" : "ReviewInOutlook";
                            metadata["AttachmentPreparationCompletedAt"] = DateTimeOffset.Now.ToString("o");
                        }
                    }
                    catch (Exception reviewEx)
                    {
                        metadata["ManualReviewError"] = DescribeException(reviewEx);
                        Log("Job " + jobId + " picker or Outlook handoff failed: " + DescribeException(reviewEx), "ERROR");
                        if (IsRecoverablePickerUiFailure(reviewEx))
                        {
                            WaitForJobPreparationPayloadsToSettle(pickerPreparationTask, attachmentPreparationTask);
                            try
                            {
                                RequeueProcessingJob(processingDirectory, jobId, "picker UI resource failure");
                            }
                            catch (Exception requeueEx)
                            {
                                Log("Job " + jobId + " could not be requeued after picker UI resource failure; it will be recovered by the restarted agent: " + requeueEx.Message, "WARN");
                            }

                            RequestAgentRecycle("picker UI resource failure while opening job " + jobId, true);
                            return;
                        }
                    }
                }

                if (reviewResult != null)
                {
                    metadata["Status"] = reviewResult.Status;
                    metadata["ActualRecipient"] = reviewResult.ActualRecipient;
                    metadata["EntryId"] = reviewResult.EntryId;
                    metadata["CreatedAt"] = DateTimeOffset.Now.ToString("o");
                    string archiveRoot = string.Equals(reviewResult.Status, "Sent", StringComparison.OrdinalIgnoreCase) ? _paths.Sent : _paths.Drafts;
                    archiveDirectory = ArchiveMetadataOnly(processingDirectory, archiveRoot, metadata, "DeletedAfterOutlookHandoff");
                    string completionDetail = string.Equals(reviewResult.Status, "Sent", StringComparison.OrdinalIgnoreCase)
                        ? "Recipient was selected in the picker; Outlook was asked to send the message. No local payload copy was retained."
                        : "Recipient was selected in the picker; Outlook is open for final review. No local payload copy was retained.";
                    Log("Job " + jobId + " completed with status " + reviewResult.Status + " after curated recipient selection; local payload files were deleted and metadata was archived to " + archiveDirectory + ".");
                    FinalizeTerminalJob(jobId, reviewResult.Status, reviewResult.ActualRecipient, senderDetails, completionDetail);
                }
                else
                {
                    PreparedPickerJob preparedJob = CompletePickerPreparation(pickerPreparationTask);
                    attachmentPreparationTask = preparedJob.AttachmentPreparationTask;
                    string attachmentPath = CompleteAttachmentPathFromPreparation(preparedJob);
                    attachmentPath = CompleteAttachmentPreparation(attachmentPreparationTask);
                    if (pickerResult != null && pickerResult.Outcome == RecipientPickerOutcome.TimedOut)
                    {
                        metadata["Status"] = "PickerTimedOut";
                    }

                    metadata["AttachmentFile"] = Path.GetFileName(attachmentPath);
                    metadata["DocumentPreparationCompletedAt"] = DateTimeOffset.Now.ToString("o");
                    metadata["AttachmentPreparationCompletedAt"] = DateTimeOffset.Now.ToString("o");
                    metadata["CreatedAt"] = DateTimeOffset.Now.ToString("o");
                    archiveDirectory = ArchiveMetadataOnly(processingDirectory, _paths.Unmatched, metadata, "DeletedAfterAbandonment");
                    if (pickerResult != null && pickerResult.Outcome == RecipientPickerOutcome.TimedOut)
                    {
                        string timeoutText = DescribePickerTimeout(_config.Processing.PickerInactivityTimeoutSeconds);
                        Log("Job " + jobId + " archived to unmatched because the picker closed after " + timeoutText + "; local payload files were deleted and metadata was archived to " + archiveDirectory + ".");
                        FinalizeTerminalJob(jobId, "PickerTimedOut", string.Empty, senderDetails, "The picker closed after " + timeoutText + ". No local payload copy was retained.");
                    }
                    else
                    {
                        Log("Job " + jobId + " archived to unmatched because no curated recipient was selected; local payload files were deleted and metadata was archived to " + archiveDirectory + ".");
                        FinalizeTerminalJob(jobId, "PickerRequired", string.Empty, senderDetails, "No curated recipient was selected. No local payload copy was retained.");
                    }
                }

                return;
            }
            catch (Exception ex)
            {
                string detailedError = DescribeException(ex);
                WaitForJobPreparationPayloadsToSettle(pickerPreparationTask, attachmentPreparationTask);
                try
                {
                    Dictionary<string, object> failedMetadata = new Dictionary<string, object>
                    {
                        { "Status", "Failed" },
                        { "JobId", jobId },
                        { "Error", detailedError },
                        { "CreatedAt", DateTimeOffset.Now.ToString("o") }
                    };
                    MergeJobOriginMetadata(failedMetadata, LoadJobMetadata(processingDirectory));
                    archiveDirectory = ArchiveMetadataOnly(processingDirectory, _paths.Failed, failedMetadata, "DeletedAfterFailure");
                    Log("Job " + jobId + " failed; local payload files were deleted and metadata was archived to " + archiveDirectory + ": " + detailedError, "ERROR");
                }
                catch (Exception archiveEx)
                {
                    Log("Job " + jobId + " failed and its metadata-only archive could not be created: " + archiveEx.Message, "ERROR");
                }

                FinalizeTerminalJob(jobId, "Failed", string.Empty, senderDetails, detailedError);
            }
        }

        private void ProcessStagingJobWithEarlyPicker(string stagingJobDirectory)
        {
            string jobId = Path.GetFileName(stagingJobDirectory);
            List<RecipientRecord> recipientsForJob = GetRecipientSnapshot();
            bool requiresRecoveryReview = false;
            Task<PreparedPickerJob> pickerPreparationTask = StartCommittedJobPreparationAsync(jobId);
            Dictionary<string, object> metadata = CreateInitialPickerMetadata(jobId, "job.xps", string.Empty, requiresRecoveryReview);
            MergeJobOriginMetadata(metadata, LoadJobMetadata(stagingJobDirectory));
            metadata["Status"] = "PickerRequired";
            metadata["AttachmentPreparation"] = "Background";
            metadata["DocumentPreparation"] = "Background";
            metadata["SelectionWindowTimeoutSeconds"] = _config.Processing.PickerInactivityTimeoutSeconds;
            OutlookResult reviewResult = null;
            RecipientPickerResult pickerResult = null;
            PreparedPickerJob preparedJob = null;
            string archiveDirectory = null;
            SenderDetails senderDetails = null;

            try
            {
                string pickerBrandImagePath = ResolvePickerBrandImagePath();
                Log("Opening early picker for staging print job " + jobId + ".");
                pickerResult = RecipientPicker.ShowPreparing(
                    recipientsForJob,
                    _config.Mail,
                    pickerPreparationTask,
                    pickerBrandImagePath,
                    TimeSpan.FromSeconds(_config.Processing.PickerInactivityTimeoutSeconds));

                if ((pickerResult == null || pickerResult.SelectedRecipient == null) && !pickerPreparationTask.IsCompleted)
                {
                    metadata["Status"] = pickerResult != null && pickerResult.Outcome == RecipientPickerOutcome.TimedOut
                        ? "PickerTimedOut"
                        : "PickerRequired";
                    metadata["SelectionWindowOutcome"] = pickerResult != null ? pickerResult.Outcome.ToString() : "Cancelled";
                    if (pickerResult != null && pickerResult.Outcome == RecipientPickerOutcome.TimedOut)
                    {
                        metadata["SelectionWindowTimedOut"] = true;
                        metadata["SelectionWindowTimedOutAt"] = DateTimeOffset.Now.ToString("o");
                    }

                    metadata["AttachmentPreparation"] = "AbandonedBeforePayloadCommit";
                    metadata["CreatedAt"] = DateTimeOffset.Now.ToString("o");
                    archiveDirectory = ArchiveMetadataOnly(stagingJobDirectory, _paths.Unmatched, metadata, "DeletedAfterAbandonmentBeforePayloadCommit");
                    Log("Staging job " + jobId + " was archived to unmatched before payload commit because no curated recipient was selected; metadata was archived to " + archiveDirectory + ".", "WARN");
                    FinalizeTerminalJob(jobId, metadata["Status"].ToString(), string.Empty, senderDetails, "No curated recipient was selected before the print payload committed. No local payload copy was retained.");
                    return;
                }

                preparedJob = CompletePickerPreparation(pickerPreparationTask);
                Dictionary<string, string> tokens = preparedJob.Tokens ?? CreateBaseTokens(jobId, _config.Printer.Name);
                senderDetails = SenderDetailsExtractor.Extract(preparedJob.ExtractedText);
                string attachmentPath = CompleteAttachmentPathFromPreparation(preparedJob);
                metadata["AttachmentFile"] = Path.GetFileName(attachmentPath);
                metadata["DocumentPreparationCompletedAt"] = DateTimeOffset.Now.ToString("o");

                if (pickerResult != null)
                {
                    metadata["SelectionWindowOutcome"] = pickerResult.Outcome.ToString();
                    if (pickerResult.Outcome == RecipientPickerOutcome.TimedOut)
                    {
                        metadata["SelectionWindowTimedOut"] = true;
                        metadata["SelectionWindowTimedOutAt"] = DateTimeOffset.Now.ToString("o");
                    }
                }

                if (pickerResult != null && pickerResult.SelectedRecipient != null)
                {
                    tokens["RecipientName"] = pickerResult.SelectedRecipient.RecipientName;
                    tokens["RecipientEmail"] = pickerResult.SelectedRecipient.EmailAddress;
                    attachmentPath = ApplyManualAttachmentName(attachmentPath, pickerResult.AttachmentStem, tokens);
                    tokens["AttachmentName"] = Path.GetFileName(attachmentPath);

                    bool sendNow = pickerResult.Action == RecipientPickerAction.SendNow && _config.Mail.IsDirectSendAllowed();
                    MailSettings effectiveSettings = CloneMailSettings(_config.Mail);
                    effectiveSettings.RecipientOverride = pickerResult.SelectedRecipient.EmailAddress;
                    effectiveSettings.SendMode = sendNow ? "Send" : "Display";
                    effectiveSettings.SubjectTemplate = string.IsNullOrWhiteSpace(pickerResult.SubjectText) ? effectiveSettings.SubjectTemplate : pickerResult.SubjectText;
                    effectiveSettings.BodyTemplate = string.IsNullOrWhiteSpace(pickerResult.BodyText) ? effectiveSettings.BodyTemplate : pickerResult.BodyText;
                    reviewResult = OutlookMailer.Compose(effectiveSettings, attachmentPath, tokens, pickerResult.SelectedRecipient.EmailAddress);
                    metadata["ManualSelectionRecipient"] = pickerResult.SelectedRecipient.RecipientName;
                    metadata["ManualSelectionEmail"] = pickerResult.SelectedRecipient.EmailAddress;
                    metadata["ManualSelectionAction"] = sendNow ? "SendNow" : "ReviewInOutlook";
                    metadata["AttachmentPreparationCompletedAt"] = DateTimeOffset.Now.ToString("o");
                }

                if (reviewResult != null)
                {
                    metadata["Status"] = reviewResult.Status;
                    metadata["ActualRecipient"] = reviewResult.ActualRecipient;
                    metadata["EntryId"] = reviewResult.EntryId;
                    metadata["CreatedAt"] = DateTimeOffset.Now.ToString("o");
                    string archiveRoot = string.Equals(reviewResult.Status, "Sent", StringComparison.OrdinalIgnoreCase) ? _paths.Sent : _paths.Drafts;
                    archiveDirectory = ArchiveMetadataOnly(preparedJob.ProcessingDirectory, archiveRoot, metadata, "DeletedAfterOutlookHandoff");
                    string completionDetail = string.Equals(reviewResult.Status, "Sent", StringComparison.OrdinalIgnoreCase)
                        ? "Recipient was selected in the picker; Outlook was asked to send the message. No local payload copy was retained."
                        : "Recipient was selected in the picker; Outlook is open for final review. No local payload copy was retained.";
                    Log("Job " + jobId + " completed with status " + reviewResult.Status + " after early picker curated recipient selection; local payload files were deleted and metadata was archived to " + archiveDirectory + ".");
                    FinalizeTerminalJob(jobId, reviewResult.Status, reviewResult.ActualRecipient, senderDetails, completionDetail);
                }
                else
                {
                    metadata["Status"] = pickerResult != null && pickerResult.Outcome == RecipientPickerOutcome.TimedOut
                        ? "PickerTimedOut"
                        : "PickerRequired";
                    metadata["AttachmentPreparationCompletedAt"] = DateTimeOffset.Now.ToString("o");
                    metadata["CreatedAt"] = DateTimeOffset.Now.ToString("o");
                    archiveDirectory = ArchiveMetadataOnly(preparedJob.ProcessingDirectory, _paths.Unmatched, metadata, "DeletedAfterAbandonment");
                    if (pickerResult != null && pickerResult.Outcome == RecipientPickerOutcome.TimedOut)
                    {
                        string timeoutText = DescribePickerTimeout(_config.Processing.PickerInactivityTimeoutSeconds);
                        Log("Job " + jobId + " archived to unmatched because the early picker closed after " + timeoutText + "; local payload files were deleted and metadata was archived to " + archiveDirectory + ".");
                        FinalizeTerminalJob(jobId, "PickerTimedOut", string.Empty, senderDetails, "The picker closed after " + timeoutText + ". No local payload copy was retained.");
                    }
                    else
                    {
                        Log("Job " + jobId + " archived to unmatched because no curated recipient was selected in the early picker; local payload files were deleted and metadata was archived to " + archiveDirectory + ".");
                        FinalizeTerminalJob(jobId, "PickerRequired", string.Empty, senderDetails, "No curated recipient was selected. No local payload copy was retained.");
                    }
                }

                DeleteEmptyStagingDirectory(stagingJobDirectory);
            }
            catch (Exception ex)
            {
                string detailedError = DescribeException(ex);
                if (IsRecoverablePickerUiFailure(ex))
                {
                    preparedJob = WaitForPickerPreparationToSettle(pickerPreparationTask);
                    if (preparedJob != null &&
                        !string.IsNullOrWhiteSpace(preparedJob.ProcessingDirectory) &&
                        Directory.Exists(preparedJob.ProcessingDirectory))
                    {
                        WaitForAttachmentPreparationToSettle(preparedJob.AttachmentPreparationTask);
                        try
                        {
                            RequeueProcessingJob(preparedJob.ProcessingDirectory, jobId, "early picker UI resource failure");
                        }
                        catch (Exception requeueEx)
                        {
                            Log("Job " + jobId + " could not be requeued after early picker UI resource failure; it will be recovered by the restarted agent: " + requeueEx.Message, "WARN");
                        }
                    }
                    else
                    {
                        Log("Job " + jobId + " hit an early picker UI resource failure before a committed payload was available; the restarted agent will retry any preserved spool or incoming job.", "WARN");
                    }

                    RequestAgentRecycle("early picker UI resource failure while opening job " + jobId, true);
                    DeleteEmptyStagingDirectory(stagingJobDirectory);
                    return;
                }

                try
                {
                    if (preparedJob == null)
                    {
                        preparedJob = WaitForPickerPreparationToSettle(pickerPreparationTask);
                    }

                    Dictionary<string, object> failedMetadata = new Dictionary<string, object>
                    {
                        { "Status", "Failed" },
                        { "JobId", jobId },
                        { "Error", detailedError },
                        { "CreatedAt", DateTimeOffset.Now.ToString("o") }
                    };
                    string failedSourceDirectory = preparedJob != null &&
                        !string.IsNullOrWhiteSpace(preparedJob.ProcessingDirectory) &&
                        Directory.Exists(preparedJob.ProcessingDirectory)
                            ? preparedJob.ProcessingDirectory
                            : ResolveBestFailureSourceDirectory(jobId, stagingJobDirectory);
                    MergeJobOriginMetadata(failedMetadata, LoadJobMetadata(failedSourceDirectory));
                    archiveDirectory = ArchiveMetadataOnly(failedSourceDirectory, _paths.Failed, failedMetadata, "DeletedAfterFailure");
                    Log("Job " + jobId + " failed after early picker; local payload files were deleted and metadata was archived to " + archiveDirectory + ": " + detailedError, "ERROR");
                }
                catch (Exception archiveEx)
                {
                    Log("Job " + jobId + " failed after early picker and its metadata-only archive could not be created: " + archiveEx.Message, "ERROR");
                }

                FinalizeTerminalJob(jobId, "Failed", string.Empty, senderDetails, detailedError);
                DeleteEmptyStagingDirectory(stagingJobDirectory);
            }
        }

        private void RequeueProcessingJob(string processingDirectory, string jobId, string reason)
        {
            string destinationDirectory = Path.Combine(_paths.Incoming, jobId);
            if (Directory.Exists(destinationDirectory))
            {
                destinationDirectory = destinationDirectory + "-" + RandomNameUtilities.CreateHexSuffix(2);
            }

            MoveDirectoryWithRetries(processingDirectory, destinationDirectory);
            lock (_recoveredJobIdsSync)
            {
                _recoveredJobIds.Add(Path.GetFileName(destinationDirectory));
            }

            Log("Requeued job " + jobId + " after " + reason + "; payload was preserved for retry at " + destinationDirectory + ".", "WARN");
        }

        private string ResolveBestFailureSourceDirectory(string jobId, string stagingJobDirectory)
        {
            string processingDirectory = Path.Combine(_paths.Processing, jobId);
            if (Directory.Exists(processingDirectory))
            {
                return processingDirectory;
            }

            string incomingDirectory = Path.Combine(_paths.Incoming, jobId);
            if (Directory.Exists(incomingDirectory))
            {
                return incomingDirectory;
            }

            return stagingJobDirectory;
        }

        private string ResolvePickerBrandImagePath()
        {
            string recipientSource = _config != null && _config.Paths != null ? _config.Paths.RecipientsCsvPath : null;
            if (!string.IsNullOrWhiteSpace(recipientSource))
            {
                string configDirectory = Path.GetDirectoryName(_configPath);
                string recipientPath = ResolveConfiguredPath(configDirectory, recipientSource);
                string recipientDirectory = Directory.Exists(recipientPath) ? recipientPath : Path.GetDirectoryName(recipientPath);
                string dataRoot = Directory.GetParent(recipientDirectory) != null ? Directory.GetParent(recipientDirectory).FullName : null;
                if (!string.IsNullOrWhiteSpace(dataRoot))
                {
                    string configuredDataImagePath = Path.Combine(dataRoot, "Images", "mncms_400x400.jpg");
                    if (File.Exists(configuredDataImagePath))
                    {
                        return configuredDataImagePath;
                    }
                }
            }

            return Path.Combine(_paths.Root, "data", "Images", "mncms_400x400.jpg");
        }

        private static string ResolveConfiguredPath(string basePath, string path)
        {
            string expanded = Environment.ExpandEnvironmentVariables(path);
            if (Path.IsPathRooted(expanded))
            {
                return Path.GetFullPath(expanded);
            }

            return Path.GetFullPath(Path.Combine(basePath, expanded));
        }

        private static bool IsRecoverablePickerUiFailure(Exception ex)
        {
            for (Exception current = ex; current != null; current = current.InnerException)
            {
                if (current is System.ComponentModel.Win32Exception &&
                    current.Message.IndexOf("quota", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }

                if (current.Message.IndexOf("Recipient picker UI failed to open", StringComparison.OrdinalIgnoreCase) >= 0 &&
                    current.Message.IndexOf("quota", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }
            }

            return false;
        }

        private string ArchiveMetadataOnly(string sourceDirectory, string destinationRoot, Dictionary<string, object> metadata, string payloadDisposition)
        {
            Directory.CreateDirectory(destinationRoot);
            string destinationDirectory = Path.Combine(destinationRoot, Path.GetFileName(sourceDirectory));
            if (Directory.Exists(destinationDirectory))
            {
                destinationDirectory = destinationDirectory + "-" + RandomNameUtilities.CreateHexSuffix(2);
            }

            MoveDirectoryWithRetries(sourceDirectory, destinationDirectory);
            Dictionary<string, object> retainedMetadata = BuildRetainedMetadata(metadata, payloadDisposition);

            try
            {
                DeleteArchivePayloadFiles(destinationDirectory);
            }
            catch (Exception cleanupEx)
            {
                retainedMetadata["PayloadCleanupError"] = cleanupEx.Message;
                Log("Unable to fully delete transient payload files for archived job '" + Path.GetFileName(destinationDirectory) + "': " + cleanupEx.Message, "ERROR");
            }

            WriteJson(Path.Combine(destinationDirectory, "metadata.json"), retainedMetadata);
            return destinationDirectory;
        }

        private bool HasTerminalArchiveForJob(string jobId)
        {
            if (string.IsNullOrWhiteSpace(jobId))
            {
                return false;
            }

            foreach (string archiveRoot in new[] { _paths.Sent, _paths.Drafts, _paths.Unmatched, _paths.Failed })
            {
                if (!string.IsNullOrWhiteSpace(archiveRoot) &&
                    Directory.Exists(Path.Combine(archiveRoot, jobId)))
                {
                    return true;
                }
            }

            return false;
        }

        private void ArchiveLateIncomingAfterTerminalJob(string incomingJobDirectory, string jobId)
        {
            Dictionary<string, object> metadata = new Dictionary<string, object>
            {
                { "Status", "Failed" },
                { "JobId", jobId },
                { "FailureReason", "LateIncomingAfterTerminalArchive" },
                { "Error", "A payload arrived after the job had already reached a terminal archive state. The late payload was not processed." },
                { "CreatedAt", DateTimeOffset.Now.ToString("o") }
            };
            MergeJobOriginMetadata(metadata, LoadJobMetadata(incomingJobDirectory));
            string archiveDirectory = ArchiveMetadataOnly(incomingJobDirectory, _paths.Failed, metadata, "DeletedAfterLateTerminalPayload");
            Log("Late incoming payload for terminal job " + jobId + " was failed closed; local payload files were deleted and metadata was archived to " + archiveDirectory + ".", "WARN");
            FinalizeTerminalJob(jobId, "Failed", string.Empty, null, "A late print payload arrived after this job had already reached a terminal state. The late payload was not processed.");
        }

        private bool IsOwnerMetadataMissingForOwnerMatchMode(string jobDirectory)
        {
            if (!_config.Processing.RequireJobOwnerMatch)
            {
                return false;
            }

            Dictionary<string, object> metadata = LoadJobMetadata(jobDirectory);
            if (metadata == null || metadata.Count == 0)
            {
                return false;
            }

            return string.IsNullOrWhiteSpace(GetMetadataString(metadata, "SubmittingUserSid")) &&
                string.IsNullOrWhiteSpace(GetMetadataString(metadata, "SubmittingUser"));
        }

        private void ArchiveOwnerMetadataMissingJob(string jobDirectory, string jobId)
        {
            Dictionary<string, object> metadata = new Dictionary<string, object>
            {
                { "Status", "FailedOwnerMetadataMissing" },
                { "JobId", jobId },
                { "FailureReason", "OwnerMetadataMissing" },
                { "Error", "The print job is missing submitting-user metadata while per-user job ownership matching is enabled." },
                { "CreatedAt", DateTimeOffset.Now.ToString("o") }
            };
            MergeJobOriginMetadata(metadata, LoadJobMetadata(jobDirectory));
            string archiveDirectory = ArchiveMetadataOnly(jobDirectory, _paths.Failed, metadata, "DeletedAfterOwnerMetadataMissing");
            Log("Ownerless job " + jobId + " was failed closed before picker or Outlook handoff; metadata was archived to " + archiveDirectory + ".", "WARN");
            FinalizeTerminalJob(jobId, "FailedOwnerMetadataMissing", string.Empty, null, "The print job was missing submitting-user metadata while owner matching is enabled. No picker or Outlook item was opened.");
        }

        private static Dictionary<string, object> CreateInitialPickerMetadata(string jobId, string sourceFile, string attachmentPath, bool requiresRecoveryReview)
        {
            Dictionary<string, object> metadata = new Dictionary<string, object>
            {
                { "JobId", jobId },
                { "SourceFile", sourceFile },
                { "SelectionWindowRequired", true },
                { "AttachmentFile", Path.GetFileName(attachmentPath ?? string.Empty) }
            };

            if (requiresRecoveryReview)
            {
                metadata["RecoveryReviewRequired"] = true;
                metadata["RecoveryReason"] = "Job predates the current worker session or was recovered from processing after downtime.";
            }

            return metadata;
        }

        private bool CanCurrentUserProcessJob(string jobDirectory, bool allowOwnerlessReadyJob)
        {
            if (!_config.Processing.RequireJobOwnerMatch)
            {
                return true;
            }

            Dictionary<string, object> metadata = LoadJobMetadata(jobDirectory);
            if (metadata == null || metadata.Count == 0)
            {
                if (allowOwnerlessReadyJob)
                {
                    return true;
                }

                return false;
            }

            string submittingSid = GetMetadataString(metadata, "SubmittingUserSid");
            string submittingUser = GetMetadataString(metadata, "SubmittingUser");
            string currentSid = RuntimeUserUtilities.CurrentUserSid;
            string currentUser = RuntimeUserUtilities.CurrentUserName;

            if (!string.IsNullOrWhiteSpace(submittingSid))
            {
                if (string.Equals(submittingSid, currentSid, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }

                LogOwnerMismatchOncePerInterval(jobDirectory, "Skipping job " + Path.GetFileName(jobDirectory) + " because it belongs to another Windows user SID " + submittingSid + ".");
                return false;
            }

            if (!string.IsNullOrWhiteSpace(submittingUser))
            {
                if (string.Equals(submittingUser, currentUser, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(TrimDomain(submittingUser), TrimDomain(currentUser), StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }

                LogOwnerMismatchOncePerInterval(jobDirectory, "Skipping job " + Path.GetFileName(jobDirectory) + " because it belongs to another Windows user " + submittingUser + ".");
                return false;
            }

            if (allowOwnerlessReadyJob)
            {
                Log("Processing ownerless job " + Path.GetFileName(jobDirectory) + " so it can fail closed under owner-match mode.", "WARN");
                return true;
            }

            return false;
        }

        private void LogOwnerMismatchOncePerInterval(string jobDirectory, string message)
        {
            string jobId = Path.GetFileName(jobDirectory);
            DateTime nowUtc = DateTime.UtcNow;
            DateTime lastLoggedUtc;
            lock (_ownerMismatchLogTimesUtc)
            {
                if (_ownerMismatchLogTimesUtc.TryGetValue(jobId, out lastLoggedUtc) &&
                    nowUtc - lastLoggedUtc < TimeSpan.FromMinutes(5))
                {
                    return;
                }

                _ownerMismatchLogTimesUtc[jobId] = nowUtc;
            }

            Log(message, "INFO");
        }

        private static string TrimDomain(string userName)
        {
            if (string.IsNullOrWhiteSpace(userName))
            {
                return string.Empty;
            }

            int slashIndex = userName.LastIndexOf('\\');
            if (slashIndex >= 0 && slashIndex < userName.Length - 1)
            {
                return userName.Substring(slashIndex + 1);
            }

            return userName;
        }

        private static Dictionary<string, object> LoadJobMetadata(string jobDirectory)
        {
            if (string.IsNullOrWhiteSpace(jobDirectory))
            {
                return null;
            }

            string metadataPath = Path.Combine(jobDirectory, "metadata.json");
            if (!File.Exists(metadataPath))
            {
                return null;
            }

            try
            {
                return JsonUtilities.DeserializeFromFile<Dictionary<string, object>>(metadataPath);
            }
            catch
            {
                return null;
            }
        }

        private static string GetMetadataString(Dictionary<string, object> metadata, string key)
        {
            object value;
            if (metadata == null || !metadata.TryGetValue(key, out value) || value == null)
            {
                return string.Empty;
            }

            return Convert.ToString(value, CultureInfo.InvariantCulture);
        }

        private static void MergeJobOriginMetadata(Dictionary<string, object> destination, Dictionary<string, object> source)
        {
            if (destination == null || source == null)
            {
                return;
            }

            foreach (string key in new[] { "source", "portName", "printerName", "documentName", "jobId", "capturedAtUtc", "SubmittingUser", "SubmittingUserSid", "SubmittingSessionId" })
            {
                object value;
                if (source.TryGetValue(key, out value) && value != null)
                {
                    destination[key] = value;
                }
            }
        }

        private static Dictionary<string, string> CreateBaseTokens(string jobId, string printerName)
        {
            Dictionary<string, string> tokens = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            tokens["JobId"] = jobId;
            tokens["GeneratedAt"] = DateTimeOffset.Now.ToString("yyyy-MM-dd HH:mm:ss");
            tokens["GeneratedAtDate"] = DateTimeOffset.Now.ToString("yyyy-MM-dd");
            tokens["GeneratedAtTime"] = DateTimeOffset.Now.ToString("HH:mm");
            tokens["GeneratedAtFile"] = DateTimeOffset.Now.ToString("yyyyMMdd-HHmmss");
            tokens["PrinterName"] = printerName ?? string.Empty;
            return tokens;
        }

        private Task<PreparedPickerJob> StartPickerPreparationAsync(string processingDirectory, string xpsPath, Dictionary<string, string> initialTokens)
        {
            TaskCompletionSource<PreparedPickerJob> completion = new TaskCompletionSource<PreparedPickerJob>();
            Thread preparationThread = new Thread(new ThreadStart(delegate
            {
                try
                {
                    string extractedText = XpsTextExtractor.ExtractText(xpsPath);
                    string textPath = Path.Combine(processingDirectory, Path.GetFileNameWithoutExtension(xpsPath) + ".txt");
                    File.WriteAllText(textPath, extractedText, Encoding.UTF8);

                    SenderDetails preparedSenderDetails = SenderDetailsExtractor.Extract(extractedText);
                    PrescriptionDetails preparedPrescriptionDetails = PrescriptionDetailsExtractor.Extract(extractedText);
                    Dictionary<string, string> tokens = new Dictionary<string, string>(initialTokens ?? new Dictionary<string, string>(), StringComparer.OrdinalIgnoreCase);
                    AddSenderTokens(tokens, preparedSenderDetails);
                    AddPrescriptionTokens(tokens, preparedPrescriptionDetails);
                    AddMailTokens(tokens, _config.Mail, preparedSenderDetails);

                    string attachmentPath = BuildInitialAttachmentPath(processingDirectory, _config.Mail, tokens);
                    tokens["AttachmentName"] = Path.GetFileName(attachmentPath);
                    tokens["ExtractedPreview"] = BuildExtractedPreview(extractedText);

                    Task<string> attachmentTask = StartPdfRenderingAsync(xpsPath, attachmentPath, _config.Rendering.Dpi, _config.Rendering.JpegQuality);
                    completion.SetResult(new PreparedPickerJob
                    {
                        ExtractedText = extractedText,
                        Tokens = tokens,
                        AttachmentPreparationTask = attachmentTask,
                        AttachmentName = Path.GetFileName(attachmentPath),
                        AttachmentPath = attachmentPath,
                        ProcessingDirectory = processingDirectory
                    });
                }
                catch (Exception ex)
                {
                    completion.SetException(ex);
                }
            }));

            preparationThread.Name = "printRxer picker preparation";
            preparationThread.IsBackground = true;
            preparationThread.SetApartmentState(ApartmentState.STA);
            preparationThread.Start();
            return completion.Task;
        }

        private Task<PreparedPickerJob> StartCommittedJobPreparationAsync(string jobId)
        {
            TaskCompletionSource<PreparedPickerJob> completion = new TaskCompletionSource<PreparedPickerJob>();
            Thread preparationThread = new Thread(new ThreadStart(delegate
            {
                try
                {
                    string incomingDirectory = WaitForIncomingJobDirectory(jobId, TimeSpan.FromSeconds(Math.Max(1, _config.Processing.JobPreparationTimeoutSeconds)));
                    string processingDirectory = Path.Combine(_paths.Processing, jobId);
                    if (Directory.Exists(processingDirectory))
                    {
                        processingDirectory = processingDirectory + "-" + RandomNameUtilities.CreateHexSuffix(2);
                    }

                    Directory.Move(incomingDirectory, processingDirectory);
                    string xpsPath = Directory.GetFiles(processingDirectory, "*.xps").Concat(Directory.GetFiles(processingDirectory, "*.oxps")).FirstOrDefault();
                    if (string.IsNullOrWhiteSpace(xpsPath))
                    {
                        throw new InvalidOperationException("No XPS or OXPS file was found in " + processingDirectory);
                    }

                    ValidateCommittedJobInput(processingDirectory, xpsPath);
                    long expectedWriteBytes = Math.Max(new FileInfo(xpsPath).Length * 3L, 8L * 1024L * 1024L);
                    EnsureMinimumFreeDiskSpace(expectedWriteBytes);
                    Dictionary<string, string> initialTokens = CreateBaseTokens(jobId, _config.Printer.Name);
                    PreparedPickerJob preparedJob = CompletePickerPreparation(StartPickerPreparationAsync(processingDirectory, xpsPath, initialTokens));
                    completion.SetResult(preparedJob);
                }
                catch (Exception ex)
                {
                    completion.SetException(ex);
                }
            }));

            preparationThread.Name = "printRxer committed job preparation";
            preparationThread.IsBackground = true;
            preparationThread.SetApartmentState(ApartmentState.STA);
            preparationThread.Start();
            return completion.Task;
        }

        private string WaitForIncomingJobDirectory(string jobId, TimeSpan timeout)
        {
            DateTime deadlineUtc = DateTime.UtcNow.Add(timeout);
            string incomingDirectory = Path.Combine(_paths.Incoming, jobId);
            string stagingDirectory = Path.Combine(_paths.Spool, jobId);
            TimeSpan metadataOnlyGrace = TimeSpan.FromSeconds(15);
            while (DateTime.UtcNow <= deadlineUtc)
            {
                if (Directory.Exists(incomingDirectory) && IsIncomingJobReady(incomingDirectory))
                {
                    return incomingDirectory;
                }

                if (IsStaleMetadataOnlyStagingJob(stagingDirectory, metadataOnlyGrace))
                {
                    throw new System.TimeoutException("The print job produced metadata but no XPS/OXPS payload file after " + ((int)metadataOnlyGrace.TotalSeconds).ToString(CultureInfo.InvariantCulture) + " seconds.");
                }

                Thread.Sleep(100);
            }

            throw new System.TimeoutException("Timed out waiting for committed print job " + jobId + " to arrive in incoming.");
        }

        private static bool IsStaleMetadataOnlyStagingJob(string stagingDirectory, TimeSpan grace)
        {
            if (string.IsNullOrWhiteSpace(stagingDirectory) || !Directory.Exists(stagingDirectory))
            {
                return false;
            }

            if (!File.Exists(Path.Combine(stagingDirectory, "metadata.json")))
            {
                return false;
            }

            if (Directory.GetFiles(stagingDirectory, "*.xps").Length > 0 ||
                Directory.GetFiles(stagingDirectory, "*.oxps").Length > 0)
            {
                return false;
            }

            return DateTime.UtcNow - Directory.GetLastWriteTimeUtc(stagingDirectory) >= grace;
        }

        private void ValidateCommittedJobInput(string processingDirectory, string xpsPath)
        {
            string metadataPath = Path.Combine(processingDirectory, "metadata.json");
            if (!File.Exists(metadataPath))
            {
                throw new InvalidOperationException("The print job is missing metadata.json after the configured stability grace period. The job will not be processed as a trusted printRxer job.");
            }

            Dictionary<string, object> metadata = LoadJobMetadata(processingDirectory);
            if (_config.Processing.RequireJobOwnerMatch)
            {
                string submittingSid = GetMetadataString(metadata, "SubmittingUserSid");
                string submittingUser = GetMetadataString(metadata, "SubmittingUser");
                if (string.IsNullOrWhiteSpace(submittingSid) && string.IsNullOrWhiteSpace(submittingUser))
                {
                    throw new InvalidOperationException("The print job is missing submitting-user metadata while per-user job ownership matching is enabled.");
                }

                if (!CanCurrentUserProcessJob(processingDirectory, false))
                {
                    throw new InvalidOperationException("The print job belongs to a different Windows user and will not be processed by this user session.");
                }
            }

            long maxInputBytes = _config.Processing.MaxInputBytes;
            if (maxInputBytes > 0)
            {
                long inputBytes = new FileInfo(xpsPath).Length;
                if (inputBytes > maxInputBytes)
                {
                    throw new InvalidOperationException("The XPS/OXPS payload is " + inputBytes.ToString(CultureInfo.InvariantCulture) + " bytes, which exceeds the configured maximum of " + maxInputBytes.ToString(CultureInfo.InvariantCulture) + " bytes.");
                }
            }
        }

        private static void DeleteEmptyStagingDirectory(string stagingJobDirectory)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(stagingJobDirectory) &&
                    Directory.Exists(stagingJobDirectory) &&
                    Directory.GetFileSystemEntries(stagingJobDirectory).Length == 0)
                {
                    Directory.Delete(stagingJobDirectory, false);
                }
            }
            catch
            {
            }
        }

        private PreparedPickerJob CompletePickerPreparation(Task<PreparedPickerJob> pickerPreparationTask)
        {
            if (pickerPreparationTask == null)
            {
                throw new InvalidOperationException("The prescription preparation task was not started.");
            }

            try
            {
                if (!pickerPreparationTask.Wait(TimeSpan.FromSeconds(Math.Max(1, _config.Processing.JobPreparationTimeoutSeconds))))
                {
                    throw new System.TimeoutException("Prescription preparation exceeded the configured timeout of " + _config.Processing.JobPreparationTimeoutSeconds.ToString(CultureInfo.InvariantCulture) + " seconds.");
                }
            }
            catch (AggregateException ex)
            {
                Exception inner = ex.InnerExceptions != null && ex.InnerExceptions.Count == 1
                    ? ex.InnerExceptions[0]
                    : ex;
                throw new InvalidOperationException("The prescription details could not be prepared.", inner);
            }

            if (pickerPreparationTask.IsFaulted)
            {
                Exception inner = pickerPreparationTask.Exception != null ? pickerPreparationTask.Exception.GetBaseException() : null;
                throw new InvalidOperationException("The prescription details could not be prepared.", inner);
            }

            return pickerPreparationTask.Result;
        }

        private PreparedPickerJob WaitForPickerPreparationToSettle(Task<PreparedPickerJob> pickerPreparationTask)
        {
            if (pickerPreparationTask == null)
            {
                return null;
            }

            try
            {
                pickerPreparationTask.Wait(TimeSpan.FromSeconds(Math.Max(1, _config.Processing.JobPreparationTimeoutSeconds)));
            }
            catch
            {
            }

            if (pickerPreparationTask.Status == TaskStatus.RanToCompletion)
            {
                return pickerPreparationTask.Result;
            }

            return null;
        }

        private void WaitForJobPreparationPayloadsToSettle(Task<PreparedPickerJob> pickerPreparationTask, Task<string> attachmentPreparationTask)
        {
            WaitForAttachmentPreparationToSettle(attachmentPreparationTask);
            PreparedPickerJob preparedJob = WaitForPickerPreparationToSettle(pickerPreparationTask);
            if (preparedJob != null)
            {
                WaitForAttachmentPreparationToSettle(preparedJob.AttachmentPreparationTask);
            }
        }

        private string CompleteAttachmentPathFromPreparation(PreparedPickerJob preparedJob)
        {
            if (preparedJob == null || preparedJob.AttachmentPreparationTask == null)
            {
                throw new InvalidOperationException("The PDF attachment preparation task was not started.");
            }

            return CompleteAttachmentPreparation(preparedJob.AttachmentPreparationTask);
        }

        private static void AddSenderTokens(Dictionary<string, string> tokens, SenderDetails senderDetails)
        {
            if (tokens == null || senderDetails == null)
            {
                return;
            }

            tokens["SenderName"] = senderDetails.Name ?? string.Empty;
            tokens["SenderOrganisation"] = senderDetails.Organisation ?? string.Empty;
            tokens["SenderPhone"] = senderDetails.Phone ?? string.Empty;
            tokens["SenderHeader"] = senderDetails.HeaderPreview ?? string.Empty;
            tokens["SenderSummary"] = senderDetails.Summary ?? string.Empty;
        }

        private static void AddMailTokens(Dictionary<string, string> tokens, MailSettings settings, SenderDetails senderDetails)
        {
            if (tokens == null)
            {
                return;
            }

            string senderName = SanitizeMailText(senderDetails != null ? senderDetails.Name : null);
            string senderSummary = SanitizeMailText(senderDetails != null ? senderDetails.Summary : null);
            string senderFacility = ExtractFacilityName(senderDetails != null ? senderDetails.Organisation : null);
            string senderDisplay = FirstNonEmpty(
                senderSummary,
                senderName,
                senderFacility,
                "Prescriber");

            string senderFileLabel = FirstNonEmpty(
                senderFacility,
                senderName,
                "Prescriber");

            string customMessage = settings != null ? (settings.CustomMessage ?? string.Empty).Trim() : string.Empty;

            tokens["DocumentType"] = "Rx";
            tokens["SenderDisplay"] = senderDisplay;
            tokens["SenderFileLabel"] = SanitizeFileComponent(senderFileLabel);
            tokens["SenderNameSafe"] = SanitizeFileComponent(senderName);
            tokens["SenderOrganisationSafe"] = SanitizeFileComponent(senderFacility);
            tokens["SenderFacility"] = senderFacility;
            tokens["SenderFacilitySafe"] = SanitizeFileComponent(senderFacility);
            string senderFacilitySubject = ShortenForSubject(senderFacility, 72);
            tokens["SenderFacilitySubject"] = senderFacilitySubject;
            tokens["SenderFacilitySubjectSegment"] = string.IsNullOrWhiteSpace(senderFacilitySubject) ? string.Empty : senderFacilitySubject + " - ";
            tokens["HospitalName"] = senderFacility;
            tokens["HospitalNameSubject"] = GetTokenStatic(tokens, "SenderFacilitySubject", string.Empty);
            tokens["HospitalNameSubjectSegment"] = GetTokenStatic(tokens, "SenderFacilitySubjectSegment", string.Empty);
            tokens["SenderNameLine"] = string.IsNullOrWhiteSpace(senderName) ? string.Empty : "Prescriber: " + senderName + "\r\n";
            string senderPhone = GetTokenStatic(tokens, "SenderPhone", string.Empty);
            tokens["SenderPhoneLine"] = string.IsNullOrWhiteSpace(senderPhone) ? string.Empty : "Phone: " + senderPhone + "\r\n";
            tokens["SenderOrganisationLine"] = string.IsNullOrWhiteSpace(senderFacility) ? string.Empty : "Facility: " + senderFacility + "\r\n";
            tokens["SenderFacilityLine"] = tokens["SenderOrganisationLine"];
            tokens["UserMessage"] = customMessage;
            tokens["UserMessageBlock"] = string.IsNullOrWhiteSpace(customMessage)
                ? string.Empty
                : "Additional note:\r\n" + customMessage + "\r\n\r\n";
        }

        private static void AddPrescriptionTokens(Dictionary<string, string> tokens, PrescriptionDetails prescriptionDetails)
        {
            if (tokens == null)
            {
                return;
            }

            string rxName = prescriptionDetails != null ? (prescriptionDetails.RxName ?? string.Empty).Trim() : string.Empty;
            string patientName = prescriptionDetails != null ? (prescriptionDetails.PatientName ?? string.Empty).Trim() : string.Empty;
            string rxNameSubject = string.IsNullOrWhiteSpace(rxName) ? "Prescription" : ShortenForSubject(rxName, 72);

            tokens["RxName"] = rxName;
            tokens["RxNameSafe"] = SanitizeFileComponent(rxName);
            tokens["RxNameSubject"] = rxNameSubject;
            string medicationLine = string.IsNullOrWhiteSpace(rxName) ? string.Empty : "Medication: " + rxName + "\r\n";
            tokens["MedicationNameLine"] = medicationLine;
            tokens["RxNameLine"] = string.Empty;
            tokens["PatientName"] = patientName;
            tokens["PatientNameLine"] = string.IsNullOrWhiteSpace(patientName) ? string.Empty : "Patient: " + patientName + "\r\n";
        }

        private static string SanitizeMailText(string value)
        {
            string normalized = TextUtilities.NormalizeWhitespace(value);
            if (string.IsNullOrWhiteSpace(normalized))
            {
                return string.Empty;
            }

            return Regex.Replace(normalized, @"\bpractice\b", "Facility", RegexOptions.IgnoreCase);
        }

        private static string ExtractFacilityName(string value)
        {
            string normalized = SanitizeMailText(value);
            if (string.IsNullOrWhiteSpace(normalized))
            {
                return string.Empty;
            }

            normalized = Regex.Replace(
                normalized,
                @"^\s*(?:facility|hospital|clinic|surgery|medical\s+centre|medical\s+center|health\s+centre|health\s+center|organisation|organization)\s*[:\-]\s*",
                string.Empty,
                RegexOptions.IgnoreCase);

            return TextUtilities.NormalizeWhitespace(normalized);
        }

        private static string ShortenForSubject(string value, int maxLength)
        {
            string normalized = TextUtilities.NormalizeWhitespace(value);
            if (string.IsNullOrWhiteSpace(normalized) || normalized.Length <= maxLength)
            {
                return normalized;
            }

            if (maxLength <= 3)
            {
                return normalized.Substring(0, maxLength);
            }

            return normalized.Substring(0, maxLength - 3).TrimEnd() + "...";
        }

        private static void ApplyPerJobNoteTokens(Dictionary<string, string> tokens, MailSettings settings, string perJobNote)
        {
            if (tokens == null)
            {
                return;
            }

            string baseMessage = settings != null ? (settings.CustomMessage ?? string.Empty).Trim() : string.Empty;
            string note = (perJobNote ?? string.Empty).Trim();

            string combined;
            if (string.IsNullOrWhiteSpace(note))
            {
                combined = baseMessage;
            }
            else if (string.IsNullOrWhiteSpace(baseMessage) || string.Equals(baseMessage, note, StringComparison.Ordinal))
            {
                combined = note;
            }
            else
            {
                combined = baseMessage + "\r\n\r\n" + note;
            }

            tokens["UserMessage"] = combined;
            tokens["UserMessageBlock"] = string.IsNullOrWhiteSpace(combined)
                ? string.Empty
                : "Additional note:\r\n" + combined + "\r\n\r\n";
        }

        private static string BuildInitialAttachmentPath(string processingDirectory, MailSettings settings, Dictionary<string, string> tokens)
        {
            string template = settings != null ? settings.AttachmentNameTemplate : null;
            string attachmentName = BuildAttachmentFileName(template, tokens);
            string targetPath = Path.Combine(processingDirectory, attachmentName);

            if (File.Exists(targetPath))
            {
                string stem = Path.GetFileNameWithoutExtension(attachmentName);
                string extension = Path.GetExtension(attachmentName);
                targetPath = Path.Combine(processingDirectory, stem + "-" + RandomNameUtilities.CreateHexSuffix(2) + extension);
            }

            return targetPath;
        }

        private Task<string> StartPdfRenderingAsync(string xpsPath, string pdfPath, int dpi, int jpegQuality)
        {
            TaskCompletionSource<string> completion = new TaskCompletionSource<string>();
            Thread renderThread = new Thread(new ThreadStart(delegate
            {
                try
                {
                    XpsPdfRenderer.RenderToPdf(xpsPath, pdfPath, dpi, jpegQuality, _config.Processing.MaxPageCount, _config.Processing.MaxRenderedPixelsPerPage);
                    completion.SetResult(pdfPath);
                }
                catch (Exception ex)
                {
                    completion.SetException(ex);
                }
            }));

            renderThread.Name = "printRxer PDF renderer";
            renderThread.IsBackground = true;
            renderThread.SetApartmentState(ApartmentState.STA);
            renderThread.Start();
            return completion.Task;
        }

        private string CompleteAttachmentPreparation(Task<string> attachmentPreparationTask)
        {
            if (attachmentPreparationTask == null)
            {
                throw new InvalidOperationException("The PDF attachment preparation task was not started.");
            }

            try
            {
                if (!attachmentPreparationTask.Wait(TimeSpan.FromSeconds(Math.Max(1, _config.Processing.RenderTimeoutSeconds))))
                {
                    throw new System.TimeoutException("PDF rendering exceeded the configured timeout of " + _config.Processing.RenderTimeoutSeconds.ToString(CultureInfo.InvariantCulture) + " seconds.");
                }
            }
            catch (AggregateException ex)
            {
                Exception inner = ex.InnerExceptions != null && ex.InnerExceptions.Count == 1
                    ? ex.InnerExceptions[0]
                    : ex;
                throw new InvalidOperationException("The PDF attachment could not be prepared.", inner);
            }

            if (attachmentPreparationTask.IsFaulted)
            {
                Exception inner = attachmentPreparationTask.Exception != null ? attachmentPreparationTask.Exception.GetBaseException() : null;
                throw new InvalidOperationException("The PDF attachment could not be prepared.", inner);
            }

            return attachmentPreparationTask.Result;
        }

        private void WaitForAttachmentPreparationToSettle(Task<string> attachmentPreparationTask)
        {
            if (attachmentPreparationTask == null || attachmentPreparationTask.IsCompleted)
            {
                return;
            }

            try
            {
                attachmentPreparationTask.Wait(TimeSpan.FromSeconds(Math.Max(1, _config.Processing.RenderTimeoutSeconds)));
            }
            catch
            {
            }
        }

        private static string ApplyManualAttachmentName(string attachmentPath, string requestedStem, Dictionary<string, string> tokens)
        {
            if (string.IsNullOrWhiteSpace(attachmentPath) || !File.Exists(attachmentPath))
            {
                return attachmentPath;
            }

            string attachmentName = NormalizeAttachmentFileName(requestedStem, tokens);
            string targetPath = Path.Combine(Path.GetDirectoryName(attachmentPath), attachmentName);
            if (string.Equals(attachmentPath, targetPath, StringComparison.OrdinalIgnoreCase))
            {
                return attachmentPath;
            }

            if (File.Exists(targetPath))
            {
                string stem = Path.GetFileNameWithoutExtension(attachmentName);
                targetPath = Path.Combine(Path.GetDirectoryName(attachmentPath), stem + "-" + RandomNameUtilities.CreateHexSuffix(2) + ".pdf");
            }

            File.Move(attachmentPath, targetPath);
            return targetPath;
        }

        private static string BuildAttachmentFileName(string template, Dictionary<string, string> tokens)
        {
            string effectiveTemplate = string.IsNullOrWhiteSpace(template) ? "Rx-{GeneratedAtFile}-{SenderFileLabel}.pdf" : template;
            string expanded = ExpandTemplateStatic(effectiveTemplate, tokens);
            return NormalizeAttachmentFileName(expanded, tokens);
        }

        private static string NormalizeAttachmentFileName(string value, Dictionary<string, string> tokens)
        {
            string stem = SanitizeFileComponent(Path.GetFileNameWithoutExtension(value ?? string.Empty));
            if (string.IsNullOrWhiteSpace(stem))
            {
                stem = SanitizeFileComponent(Path.GetFileNameWithoutExtension(GetTokenStatic(tokens, "AttachmentName", string.Empty)));
            }

            if (string.IsNullOrWhiteSpace(stem))
            {
                stem = "Rx-" + GetTokenStatic(tokens, "GeneratedAtFile", DateTimeOffset.Now.ToString("yyyyMMdd-HHmmss"));
            }

            return stem + ".pdf";
        }

        private static string DescribePickerTimeout(int timeoutSeconds)
        {
            if (timeoutSeconds <= 0)
            {
                return "3 minutes";
            }

            if (timeoutSeconds % 60 == 0)
            {
                int minutes = timeoutSeconds / 60;
                return minutes.ToString(CultureInfo.InvariantCulture) + (minutes == 1 ? " minute" : " minutes");
            }

            return timeoutSeconds.ToString(CultureInfo.InvariantCulture) + (timeoutSeconds == 1 ? " second" : " seconds");
        }

        private static Dictionary<string, object> BuildRetainedMetadata(Dictionary<string, object> metadata, string payloadDisposition)
        {
            Dictionary<string, object> retained = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            foreach (string key in new[]
            {
                "JobId",
                "Status",
                "CreatedAt",
                "SourceFile",
                "SelectionWindowRequired",
                "SelectionWindowTimeoutSeconds",
                "SelectionWindowOutcome",
                "SelectionWindowTimedOut",
                "SelectionWindowTimedOutAt",
                "RecoveryReviewRequired",
                "RecoveryReason",
                "AttachmentPreparation",
                "AttachmentPreparationCompletedAt",
                "ManualSelectionRecipient",
                "ManualSelectionEmail",
                "ManualSelectionAction",
                "ActualRecipient",
                "EntryId",
                "source",
                "portName",
                "printerName",
                "documentName",
                "jobId",
                "capturedAtUtc",
                "SubmittingUser",
                "SubmittingUserSid",
                "SubmittingSessionId",
                "FailureReason",
                "Error",
                "ManualReviewError"
            })
            {
                object value;
                if (metadata != null && metadata.TryGetValue(key, out value))
                {
                    retained[key] = value;
                }
            }

            retained["ArchivedAt"] = DateTimeOffset.Now.ToString("o");
            retained["ArchiveContents"] = "MetadataOnly";
            retained["PayloadRetained"] = false;
            retained["PayloadDisposition"] = string.IsNullOrWhiteSpace(payloadDisposition) ? "DeletedAfterTerminalStatus" : payloadDisposition;
            return retained;
        }

        private static void DeleteArchivePayloadFiles(string archiveDirectory)
        {
            if (string.IsNullOrWhiteSpace(archiveDirectory) || !Directory.Exists(archiveDirectory))
            {
                return;
            }

            string[] files = Directory.GetFiles(archiveDirectory, "*", System.IO.SearchOption.AllDirectories);
            foreach (string filePath in files)
            {
                DeleteFileWithRetries(filePath);
            }

            string[] directories = Directory.GetDirectories(archiveDirectory, "*", System.IO.SearchOption.AllDirectories);
            Array.Sort(directories, delegate(string left, string right) { return right.Length.CompareTo(left.Length); });
            foreach (string directoryPath in directories)
            {
                DeleteDirectoryWithRetries(directoryPath);
            }
        }

        private static void DeleteFileWithRetries(string filePath)
        {
            Exception lastError = null;
            for (int attempt = 0; attempt < 5; attempt++)
            {
                try
                {
                    if (!File.Exists(filePath))
                    {
                        return;
                    }

                    File.SetAttributes(filePath, FileAttributes.Normal);
                    File.Delete(filePath);
                    return;
                }
                catch (Exception ex)
                {
                    lastError = ex;
                    Thread.Sleep(100 * (attempt + 1));
                }
            }

            if (lastError != null)
            {
                throw lastError;
            }
        }

        private static void DeleteDirectoryWithRetries(string directoryPath)
        {
            Exception lastError = null;
            for (int attempt = 0; attempt < 5; attempt++)
            {
                try
                {
                    if (!Directory.Exists(directoryPath))
                    {
                        return;
                    }

                    Directory.Delete(directoryPath, false);
                    return;
                }
                catch (Exception ex)
                {
                    lastError = ex;
                    Thread.Sleep(100 * (attempt + 1));
                }
            }

            if (lastError != null)
            {
                throw lastError;
            }
        }

        private static void MoveDirectoryWithRetries(string sourceDirectory, string destinationDirectory)
        {
            Exception lastError = null;
            for (int attempt = 0; attempt < 6; attempt++)
            {
                try
                {
                    Directory.Move(sourceDirectory, destinationDirectory);
                    return;
                }
                catch (UnauthorizedAccessException ex)
                {
                    lastError = ex;
                    Thread.Sleep(150 * (attempt + 1));
                }
                catch (IOException ex)
                {
                    lastError = ex;
                    Thread.Sleep(150 * (attempt + 1));
                }
            }

            if (lastError != null)
            {
                throw lastError;
            }
        }

    }
}
