/////////////////////////////////////////////////////////////////////////////
// <copyright file="Commands.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

namespace DigitalZenWorks.Email.ToolKit.Application;

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using DigitalZenWorks.CommandLine.Commands;
using global::Common.Logging;
using Microsoft.Office.Interop.Outlook;

/// <summary>
/// Implements the Outlook command-line operations.
/// </summary>
/// <remarks>
/// The dispatcher validates command syntax and option values, using the
/// validators here, before any handler attempts an Outlook connection.
/// </remarks>
internal static class Commands
{
	private static readonly ILog Log = LogManager.GetLogger(
		System.Reflection.MethodBase.GetCurrentMethod().DeclaringType);

	/// <summary>
	/// Opens or creates the PST store specified by the command.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing the PST file path.</param>
	/// <returns>Zero if the store is available; otherwise, -1.</returns>
	internal static int AddPst(IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			string pstLocation = command.Parameters[0];

			OutlookSession session = (OutlookSession)outlook.Session;
			Store store = session.GetStore(pstLocation);

			if (store != null)
			{
				result = 0;
			}
		}

		return result;
	}

	/// <summary>
	/// Migrates DBX email data to a PST file.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing the DBX source, optional
	/// PST destination, and optional source encoding.</param>
	/// <returns>Zero if migration succeeds; otherwise, -1.</returns>
	internal static int DbxToPst(
		IOutlookService outlook, Command command)
	{
		bool connected = OutlookConnect(outlook, command);

		if (connected == false)
		{
			return -1;
		}

		int result = -1;

		Encoding encoding = GetEncoding(command);

		string dbxLocation = command.Parameters[0];
		string pstLocation = dbxLocation;

		if (command.Parameters.Count > 1)
		{
			pstLocation = command.Parameters[1];
		}

		bool success =
			Migrate.DbxToPst(dbxLocation, pstLocation, encoding);

		if (success == true)
		{
			result = 0;
		}

		return result;
	}

	/// <summary>
	/// Deletes one item from a PST file.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The validated PST file path and entry ID.
	/// </param>
	/// <returns>Zero if the item was deleted; otherwise -1.</returns>
	internal static int DeleteItem(IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			string storePath =
				CommandsOptions.GetStorePath(command.Parameters);
			CommandOption entryId = command.GetOption("i", "entry-id");

			IOutlookSession session = outlook.Session;
			OutlookStore store = OutlookStore.FromSession(session);

			bool success = store.DeleteItem(storePath, entryId.Parameter);

			if (success == true)
			{
				result = 0;
			}
		}

		return result;
	}

	/// <summary>
	/// Displays details of an Outlook item identified by its entry ID.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing the PST file path and
	/// item entry ID.</param>
	/// <returns>Zero when the command completes.</returns>
	internal static int Details(IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			IOutlookSession session = outlook.Session;
			OutlookStore outlookStore = OutlookStore.FromSession(session);

			string pstFilePath = command.Parameters[0];
			string entryId = command.Parameters[1];

			outlookStore.Details(pstFilePath, entryId);

			result = 0;
		}

		return result;
	}

	/// <summary>
	/// Migrates EML email data to a PST file.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing the EML source, PST
	/// destination, and migration options.</param>
	/// <returns>Zero if migration succeeds; otherwise, -1.</returns>
	internal static int EmlToPst(
		IOutlookService outlook, Command command)
	{
		bool connected = OutlookConnect(outlook, command);

		if (connected == false)
		{
			return -1;
		}

		int result = -1;

		string emlLocation = command.Parameters[0];
		string pstLocation = emlLocation;

		if (command.Parameters.Count > 1)
		{
			pstLocation = command.Parameters[1];
		}

		bool adjust = command.DoesOptionExist("a", "adjust");
		bool closeStore = command.DoesOptionExist("c", "close-store");

		bool success =
			Migrate.EmlToPst(emlLocation, pstLocation, adjust, closeStore);

		if (success == true)
		{
			result = 0;
		}

		return result;
	}

	/// <summary>
	/// Exports the selected folder's mail as EML files.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The source paths and output directory.</param>
	/// <returns>Zero for a complete export; otherwise -1.</returns>
	internal static int ExportEml(IOutlookService outlook, Command command)
	{
		int result = -1;

		bool valid = CommandsOptions.ValidateEmlExport(
			command,
			command.Parameters,
			out string errorMessage);

		if (valid == false)
		{
			Log.Error(errorMessage);
		}
		else
		{
			string storePath =
				CommandsOptions.GetStorePath(command.Parameters);
			string folderPath =
				CommandsOptions.GetFolderPath(command.Parameters);
			string outputDirectory =
				CommandsOptions.GetOutputDirectory(command.Parameters);

			bool connected = OutlookConnect(outlook, command);

			if (connected == true)
			{
				IOutlookSession session = outlook.Session;
				OutlookStore store = OutlookStore.FromSession(session);

				try
				{
					bool success = store.ExportEml(
						storePath, folderPath, outputDirectory);

					if (success == true)
					{
						result = 0;
					}
				}
				catch (COMException exception)
				{
					Log.Error("Unable to export EML from folder '" +
						folderPath + "' in PST '" + storePath + "': " +
						exception.Message);
				}
			}
		}

		return result;
	}

	/// <summary>
	/// Writes folder names in alphabetical order to the console.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing the PST file path,
	/// optional folder path, and recursion option.</param>
	/// <returns>Zero when the command completes.</returns>
	internal static int ListFolders(IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			IOutlookSession session = outlook.Session;
			OutlookStore outlookStore = OutlookStore.FromSession(session);

			bool recurse = command.DoesOptionExist("r", "recurse");

			string pstFilePath = command.Parameters[0];
			string folderPath = null;

			if (command.Parameters.Count > 1)
			{
				folderPath = command.Parameters[1];
				folderPath = OutlookFolder.NormalizePath(folderPath);
			}

			try
			{
				IList<string> folderNames = outlookStore.ListFolders(
					pstFilePath, folderPath, recurse);

				IOrderedEnumerable<string> sortedFolderName =
					folderNames.OrderBy(x => x);

				foreach (string folderName in sortedFolderName)
				{
					Console.WriteLine(folderName);
				}

				result = 0;
			}
			catch (System.Exception exception) when
				(exception is COMException ||
				exception is InvalidOperationException)
			{
				Log.Error("Unable to list folders of " + pstFilePath +
					" " + folderPath + ": " + exception.Message);
			}
		}

		return result;
	}

	/// <summary>
	/// Writes item entry IDs from a store or folder to the console.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing the PST file path and
	/// optional folder path.</param>
	/// <returns>Zero when the command completes.</returns>
	internal static int ListIds(IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			IOutlookSession session = outlook.Session;
			OutlookStore outlookStore = OutlookStore.FromSession(session);

			string pstFilePath = command.Parameters[0];
			string folderPath = null;

			if (command.Parameters.Count > 1)
			{
				folderPath = command.Parameters[1];
				folderPath = OutlookFolder.NormalizePath(folderPath);
			}

			try
			{
				IList<string> entryIds =
					outlookStore.GetIds(pstFilePath, folderPath);

				foreach (string entryId in entryIds)
				{
					Console.WriteLine(entryId);
				}

				result = 0;
			}
			catch (System.Exception exception) when
				(exception is COMException ||
				exception is InvalidOperationException)
			{
				Log.Error("Unable to list entry IDs of " + pstFilePath +
					" " + folderPath + ": " + exception.Message);
			}
		}

		return result;
	}

	/// <summary>
	/// Writes a store's top senders and their message counts to the console.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing the PST file path and
	/// optional sender count, which defaults to 25.</param>
	/// <returns>Zero when the command completes.</returns>
	internal static int ListTopSenders(IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			IOutlookSession session = outlook.Session;
			OutlookStore outlookStore = OutlookStore.FromSession(session);

			string pstFilePath = command.Parameters[0];
			int count = 25;

			CommandOption optionFound = command.GetOption("c", "count");

			if (optionFound != null)
			{
				count = Convert.ToInt32(
					optionFound.Parameter, CultureInfo.InvariantCulture);
			}

			IList<KeyValuePair<string, int>> topSenders =
				outlookStore.ListTopSenders(pstFilePath, count);

			foreach (KeyValuePair<string, int> sender in topSenders)
			{
				string message = string.Format(
					CultureInfo.InvariantCulture,
					"{0}: {1}",
					sender.Key,
					sender.Value.ToString(CultureInfo.InvariantCulture));
				Console.WriteLine(message);
			}

			result = 0;
		}

		return result;
	}

	/// <summary>
	/// Reports a store's duplicate items to the log and console.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing the PST file path.</param>
	/// <returns>Zero when the command completes.</returns>
	internal static int ListTotalDuplicates(
		IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			IOutlookSession session = outlook.Session;
			OutlookStore outlookStore = OutlookStore.FromSession(session);

			string pstFilePath = command.Parameters[0];

			IDictionary<string, IList<string>> duplicates =
				outlookStore.GetTotalDuplicates(pstFilePath);

			ListTotalDuplicatesOutput(outlook, duplicates, true);
			ListTotalDuplicatesOutput(outlook, duplicates, false);

			result = 0;
		}

		return result;
	}

	/// <summary>
	/// Reports duplicate item summaries and the folder paths of each copy.
	/// Reports when no group contains duplicate items.
	/// </summary>
	/// <param name="outlook">The connected Outlook service.</param>
	/// <param name="duplicates">The groups of matching item entry IDs.</param>
	/// <param name="useLog">True to write to the log; false to use the console.
	/// </param>
	internal static void ListTotalDuplicatesOutput(
		IOutlookService outlook,
		IDictionary<string, IList<string>> duplicates,
		bool useLog)
	{
		IOutlookSession session = outlook.Session;
		OutlookStore outlookStore = OutlookStore.FromSession(session);

		bool duplicatesFound = false;

		foreach (KeyValuePair<string, IList<string>> item in
			duplicates)
		{
			IList<string> duplicateSet = item.Value;

			if (duplicateSet.Count > 1)
			{
				duplicatesFound = true;
				string entryId1 = duplicateSet[0];

				MailItem mailItem =
					outlookStore.GetMailItemFromEntryId(entryId1);

				OutlookItem outlookItem = new(mailItem);
				string synopses = outlookItem.Synopses;

				string message = string.Format(
					CultureInfo.InvariantCulture,
					"Duplicates Found for: {0}",
					synopses);

				if (useLog == true)
				{
					Log.Info(message);
				}
				else
				{
					Console.WriteLine(message);
				}

				foreach (string entryId in duplicateSet)
				{
					mailItem =
						outlookStore.GetMailItemFromEntryId(entryId);

					MAPIFolder parent = mailItem.Parent;
					string path = OutlookFolder.GetFolderPath(parent);

					message = "At: " + path;

					if (useLog == true)
					{
						Log.Info(message);
					}
					else
					{
						Console.WriteLine(message);
					}
				}
			}
		}

		if (duplicatesFound == false)
		{
			string message =
				global::ToolKit.Application.Resources.NO_DUPLICATES_FOUND;

			if (useLog == true)
			{
				Log.Info(message);
			}
			else
			{
				Console.WriteLine(message);
			}
		}
	}

	/// <summary>
	/// Merges duplicate folders in a specified store or all connected stores.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing an optional PST file path
	/// and the dry-run option.</param>
	/// <returns>A task returning zero when the command completes.</returns>
	internal static async Task<int> MergeFolders(
		IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			IOutlookSession session = outlook.Session;
			OutlookStore outlookStore = OutlookStore.FromSession(session);

			bool dryRun = command.DoesOptionExist("n", "dryrun");

			if (command.Parameters.Count > 0)
			{
				string pstFile = command.Parameters[0];

				await outlookStore.MergeFoldersAsync(pstFile, dryRun).
					ConfigureAwait(false);
			}
			else
			{
				OutlookAccount outlookAccount = OutlookAccount.Instance;

				await outlookAccount.MergeFoldersAsync(dryRun).
					ConfigureAwait(false);
			}

			result = 0;
		}

		return result;
	}

	/// <summary>
	/// Merges a source PST store into a destination PST store.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing the source and destination
	/// PST file paths, in that order.</param>
	/// <returns>A task returning zero when the command completes.</returns>
	internal static async Task<int> MergeStores(
		IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			IOutlookSession session = outlook.Session;
			OutlookStore outlookStore = OutlookStore.FromSession(session);

			string sourcePst = command.Parameters[0];
			string destinationPst = command.Parameters[1];

			await outlookStore.MergeStoresAsync(sourcePst, destinationPst).
				ConfigureAwait(false);

			result = 0;
		}

		return result;
	}

	/// <summary>
	/// Moves a folder between the specified Outlook stores and folder paths.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing the source PST path,
	/// source folder path, destination PST path, and destination folder path.
	/// </param>
	/// <returns>A task returning zero when the command completes.</returns>
	internal static async Task<int> MoveFolder(
		IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			IOutlookSession session = outlook.Session;
			OutlookStore outlookStore = OutlookStore.FromSession(session);

			string sourcePst = command.Parameters[0];
			string sourcePath = command.Parameters[1];
			sourcePath = OutlookFolder.NormalizePath(sourcePath);

			string destinationPst = command.Parameters[2];
			string destinationPath = command.Parameters[3];
			destinationPath = OutlookFolder.NormalizePath(destinationPath);

			await outlookStore.MoveFolderAsync(
				sourcePst,
				sourcePath,
				destinationPst,
				destinationPath).ConfigureAwait(false);

			result = 0;
		}

		return result;
	}

	/// <summary>
	/// Removes duplicate items from a specified store or all connected stores.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing an optional PST file path
	/// and the dry-run and flush options. Dry-run takes precedence over flush.
	/// </param>
	/// <returns>A task returning zero when the command completes.</returns>
	internal static async Task<int> RemoveDuplicates(
		IOutlookService outlook, Command command)
	{
		int result = -1;

		bool connected = OutlookConnect(outlook, command);

		if (connected == true)
		{
			IOutlookSession session = outlook.Session;
			OutlookStore outlookStore = OutlookStore.FromSession(session);

			bool dryRun = command.DoesOptionExist("n", "dryrun");
			bool flush = command.DoesOptionExist("s", "flush");

			if (dryRun == true && flush == true)
			{
				// Obviously, ignore flush if dryRun is set.
				Log.Warn("Ignoring flush option as dryRun is set");
				flush = false;
			}

			if (command.Parameters.Count > 0)
			{
				string pstFilePath = command.Parameters[0];

				await outlookStore.RemoveDuplicatesAsync(
					pstFilePath, dryRun, flush).ConfigureAwait(false);
			}
			else
			{
				OutlookAccount outlookAccount = OutlookAccount.Instance;

				await outlookAccount.RemoveDuplicatesAsync(dryRun, flush).
					ConfigureAwait(false);
			}

			result = 0;
		}

		return result;
	}

	/// <summary>
	/// Removes empty folders and writes the number removed to the console.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command containing an optional PST file path.
	/// When omitted, all connected stores are processed.</param>
	/// <returns>A task returning zero when the command completes.</returns>
	internal static async Task<int> RemoveEmptyFolders(
		IOutlookService outlook, Command command)
	{
		bool connected = OutlookConnect(outlook, command);

		if (connected == false)
		{
			return -1;
		}

		OutlookAccount outlookAccount = OutlookAccount.Instance;

		int removedFolders;

		if (command.Parameters.Count > 0)
		{
			OutlookStore outlookStore = new(outlookAccount);
			string pstFilePath = command.Parameters[0];

			removedFolders =
				await outlookStore.RemoveEmptyFoldersAsync(
					pstFilePath).ConfigureAwait(false);
		}
		else
		{
			removedFolders =
				await outlookAccount.RemoveEmptyFoldersAsync().
					ConfigureAwait(false);
		}

		Console.WriteLine("Folder removed: " +
			removedFolders.ToString(CultureInfo.InvariantCulture));

		return 0;
	}

	/// <summary>
	/// Validates the optional top senders count.
	/// </summary>
	/// <param name="command">The command with the optional count value.
	/// </param>
	/// <returns>Null if the count is valid; otherwise, the error message.
	/// </returns>
	internal static string ValidateCount(Command command)
	{
		string errorMessage = null;
		CommandOption optionFound = command.GetOption("c", "count");

		if (optionFound != null)
		{
			bool isValid =
				IsIntegerInRange(optionFound.Parameter, 1, int.MaxValue);

			if (isValid == false)
			{
				errorMessage =
					"The --count (-c) value must be a positive integer.";
			}
		}

		return errorMessage;
	}

	/// <summary>
	/// Validates delete arguments before any Outlook connection.
	/// </summary>
	/// <param name="command">The command with the PST file path and entry ID.
	/// </param>
	/// <returns>Null if the arguments are valid; otherwise, the error message.
	/// </returns>
	internal static string ValidateDeleteItem(Command command)
	{
		string errorMessage = null;
		CommandOption entryId = command.GetOption("i", "entry-id");

		bool countValid = CommandsOptions.HasArgumentCount(
			command.Parameters, 1, 1);

		if (countValid == false ||
			string.IsNullOrWhiteSpace(entryId?.Parameter) == true)
		{
			errorMessage = "Usage: delete <PST> --entry-id <id>.";
		}
		else if (CommandsOptions.IsValidPstFile(command.Parameters[0]) == false)
		{
			errorMessage = "Invalid or missing source PST: " +
				command.Parameters[0];
		}

		return errorMessage;
	}

	/// <summary>
	/// Validates the optional Outlook probe timeout.
	/// </summary>
	/// <param name="command">The command with the optional timeout value.
	/// </param>
	/// <returns>Null if the timeout is valid; otherwise, the error message.
	/// </returns>
	internal static string ValidateTimeout(Command command)
	{
		string errorMessage = null;
		CommandOption optionFound = command.GetOption("t", "timeout");

		if (optionFound != null)
		{
			int maxTimeoutSeconds = int.MaxValue / 1000;
			bool isValid = IsIntegerInRange(
				optionFound.Parameter, 0, maxTimeoutSeconds);

			if (isValid == false)
			{
				errorMessage = "The --timeout (-t) value must be an integer " +
					"between 0 and 2147483 seconds.";
			}
		}

		return errorMessage;
	}

	/// <summary>
	/// Resolves the optional source encoding supplied by the command.
	/// </summary>
	/// <param name="command">The command with the encoding option.</param>
	/// <returns>The requested encoding, or null when no option is supplied.
	/// </returns>
	private static Encoding GetEncoding(Command command)
	{
		Encoding encoding = null;

		CommandOption optionFound = command.GetOption("e", "encoding");

		if (optionFound != null)
		{
			string encodingName = optionFound.Parameter;

			encoding = Encoding.GetEncoding(encodingName);
		}

		return encoding;
	}

	private static int GetTimeOutSeconds(Command command)
	{
		int timeoutSeconds = 10;
		CommandOption optionFound = command.GetOption("t", "timeout");

		if (optionFound != null)
		{
			// ValidateTimeout has already accepted this value.
			timeoutSeconds = int.Parse(
				optionFound.Parameter,
				NumberStyles.Integer,
				CultureInfo.InvariantCulture);
		}

		return timeoutSeconds;
	}

	private static bool IsIntegerInRange(
		string value, int minimum, int maximum)
	{
		bool isParsed = int.TryParse(
			value,
			NumberStyles.Integer,
			CultureInfo.InvariantCulture,
			out int number);

		bool isInRange = isParsed == true &&
			number >= minimum && number <= maximum;

		return isInRange;
	}

	/// <summary>
	/// Connects to Outlook, with the optional probe timeout.
	/// </summary>
	/// <param name="outlook">The service used to connect to Outlook.</param>
	/// <param name="command">The command with the optional timeout value.
	/// </param>
	/// <returns>True when the connection succeeds.</returns>
	private static bool OutlookConnect(
		IOutlookService outlook, Command command)
	{
		int timeoutSeconds = GetTimeOutSeconds(command);

		bool connected = outlook.Connect(timeoutSeconds);

		if (connected == false)
		{
			Log.Error("Unable to Continue");
		}

		return connected;
	}
}
