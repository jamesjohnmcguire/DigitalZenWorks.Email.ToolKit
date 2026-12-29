/////////////////////////////////////////////////////////////////////////////
// <copyright file="OutlookFolder.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

namespace DigitalZenWorks.Email.ToolKit;

using global::Common.Logging;
using global::ToolKit.Library;
using Microsoft.Office.Interop.Outlook;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

/// <summary>
/// Delegate for a folder.
/// </summary>
/// <param name="folder">The folder to act upon.</param>
/// <param name="conditional">A conditional clause to use within
/// the delegate.</param>
/// <returns>A value processed from the delegate.</returns>
public delegate int FolderAction(MAPIFolder folder, bool conditional);

/// <summary>
/// Delegate for a folder.
/// </summary>
/// <param name="folder">The folder to act upon.</param>
/// <param name="conditional">A conditional clause to use within
/// the delegate.</param>
/// <returns>A value processed from the delegate.</returns>
public delegate Task<int> FolderActionAsync(
	MAPIFolder folder, bool conditional);

/// <summary>
/// Item action Delegate.
/// </summary>
/// <param name="folder">The folder to use.</param>
/// <param name="item">The item to use.</param>
public delegate void ItemAction(
	MAPIFolder folder, object item);

/// <summary>
/// Item action Delegate.
/// </summary>
/// <param name="folder">The folder to use.</param>
/// <param name="item">The item to use.</param>
/// <returns>A value processed from the delegate.</returns>
public delegate Task ItemActionAsync(
	MAPIFolder folder, object item);

/// <summary>
/// Item action Delegate.
/// </summary>
/// <param name="item">The item to use.</param>
/// <param name="folder">The folder to use.</param>
public delegate void ItemActionMove(object item, MAPIFolder folder);

/// <summary>
/// Item action Delegate.
/// </summary>
/// <param name="item">The item to use.</param>
/// <param name="folder">The folder to use.</param>
/// <returns>A <see cref="Task"/> representing the asynchronous
/// operation.</returns>
public delegate Task ItemActionMoveAsync(object item, MAPIFolder folder);

/// <summary>
/// Item action Delegate.
/// </summary>
/// <param name="item">The item to use.</param>
public delegate void ItemIteratorAction(object item);

/// <summary>
/// Item action Delegate.
/// </summary>
/// <param name="item">The item to use.</param>
/// <returns>A <see cref="Task"/> representing the asynchronous
/// operation.</returns>
public delegate Task ItemIteratorActionAsync(object item);

/// <summary>
/// Represents an Outlook Folder.
/// </summary>
public class OutlookFolder
{
	private static readonly ILog Log = LogManager.GetLogger(
		System.Reflection.MethodBase.GetCurrentMethod().DeclaringType);

	private static readonly string[] DeletedFolders =
	[
		"Deleted Items", "Deleted Messages"
	];

	private static readonly string[] ReservedFolders =
	[
		"Calendar", "Contacts", "Conversation Action Settings",
		"Deleted Items", "Deleted Messages", "Drafts", "Inbox",
		"Junk E-mail", "Journal", "Notes", "Outbox", "Quick Step Settings",
		"RSS Feeds", "Search Folders", "Sent Items", "Tasks"
	];

	private static readonly IList<string> DuplicatePatternsInternal =
	[
		@"\s*\(\d*?\)$", @"^\s+(?=[a-zA-Z])+", @"^_+(?=[a-zA-Z])+",
		@"_\d$", @"(?<=[a-zA-Z0-9])_$", @"^[a-fA-F]{1}\d{1}_",

		// Matches Something  ab2 (2 spaces and 2 or 3 hex numbers)
		@"(?<=[a-zA-Z0-9&,])\s{2,3}[0-9a-fA-F]{2,3}$",

		// Matches Something ab2 (at least 1 space and 3 hex numbers)
		@"(?<=[a-zA-Z0-9&-,])\s+[0-9a-fA-F]{3}$",

		// Matches Something@ 896
		// (at least 1 space and 2 or 3 hex numbers)
		@"(?<=[a-zA-Z0-9&,])@\s+[0-9a-fA-F]{2,3}$",

		// Matches Something - 77f (1 space and 2 or3 hex numbers)
		@"(?<=[a-zA-Z0-9&,])\s{1}-\s{1}[0-9a-fA-F]{2,3}$",
		@"\s*-\s*Copy$", @"^[A-F]{1}_"
	];

	private readonly MAPIFolder folder;

	private readonly OutlookSession outlookSession;

	private readonly Dictionary<string, int> sendersCounts = [];

	private IDictionary<string, IList<string>> storeHashTable =
		new Dictionary<string, IList<string>>();

	/// <summary>
	/// Initializes a new instance of the
	/// <see cref="OutlookFolder"/> class.
	/// </summary>
	/// <param name="outlookAccount">The outlook account object.</param>
	public OutlookFolder(OutlookAccount outlookAccount)
	{
		if (outlookAccount != null)
		{
			outlookSession = outlookAccount.OutlookSession;
		}
	}

	/// <summary>
	/// Initializes a new instance of the
	/// <see cref="OutlookFolder"/> class.
	/// </summary>
	/// <param name="outlookAccount">The outlook account object.</param>
	/// <param name="folder">The folder object.</param>
	public OutlookFolder(OutlookAccount outlookAccount, MAPIFolder folder)
		: this(outlookAccount)
	{
		this.folder = folder;
	}

	/// <summary>
	/// Initializes a new instance of the
	/// <see cref="OutlookFolder"/> class.
	/// </summary>
	/// <param name="folder">The Outlook folder to wrap.</param>
	internal OutlookFolder(MAPIFolder folder)
	{
		this.folder = folder;
	}

	/// <summary>
	/// Initializes a new instance of the
	/// <see cref="OutlookFolder"/> class.
	/// </summary>
	/// <param name="outlookSession">The outlook session encapsulation
	/// object.</param>
	internal OutlookFolder(OutlookSession outlookSession)
	{
		this.outlookSession = outlookSession;
	}

	/// <summary>
	/// Gets duplicate patterns list.
	/// </summary>
	/// <value>Duplicate patterns list.</value>
	public static IList<string> DuplicatePatterns
	{
		get { return DuplicatePatternsInternal; }
	}

	/// <summary>
	/// Gets or sets the amount of removed duplicates.
	/// </summary>
	/// <value>The amount of removed duplicates.</value>
	public int RemovedDuplicates { get; set; }

	/// <summary>
	/// Gets or sets the amount of duplicate sets.
	/// </summary>
	/// <remarks>A duplicate set is the set of emails that have the same
	/// hash signature.</remarks>
	/// <value>The amount of duplicate sets.</value>
	public int DuplicatesSets { get; set; }

	/// <summary>
	/// Adds or retrieves a folder without normalizing its name.
	/// </summary>
	/// <param name="parentFolder">The parent folder.</param>
	/// <param name="folderName">The folder name to preserve.</param>
	/// <returns>The added or existing folder, or null if not available.
	/// </returns>
	public static MAPIFolder AddFolder(
		MAPIFolder parentFolder, string folderName)
	{
		MAPIFolder folder = AddFolder(parentFolder, folderName, false);

		return folder;
	}

	/// <summary>
	/// Add folder in safe context.
	/// </summary>
	/// <remarks>If there is a folder already existing with the given
	/// folder name, this method will return that folder.</remarks>
	/// <param name="parentFolder">The parent folder.</param>
	/// <param name="folderName">The new folder name.</param>
	/// <param name="normalizeFolderName">Whether to remove recognized
	/// duplicate-name patterns before creating a new folder.</param>
	/// <returns>The added or existing folder.</returns>
	public static MAPIFolder AddFolder(
		MAPIFolder parentFolder,
		string folderName,
		bool normalizeFolderName = false)
	{
		MAPIFolder pstFolder = null;

		if (parentFolder != null && !string.IsNullOrWhiteSpace(folderName))
		{
			pstFolder = GetSubFolder(parentFolder, folderName);

			if (pstFolder == null)
			{
				if (normalizeFolderName == true)
				{
					folderName = NormalizeFolderName(folderName);
				}

				string parentPath = GetFolderPath(parentFolder);
				Log.Info("At: " + parentPath + " Adding outlook folder: " +
					folderName);

				try
				{
					pstFolder = parentFolder.Folders.Add(folderName);
				}
				catch (COMException exception)
				{
					Log.Warn(exception.ToString());
				}
			}
		}

		return pstFolder;
	}

	/// <summary>
	/// Create folder path.
	/// </summary>
	/// <param name="store">The PST file store to use.</param>
	/// <param name="path">The full path to create.</param>
	/// <returns>The folder with the full path.</returns>
	public static MAPIFolder CreateFolderPath(Store store, string path)
	{
		MAPIFolder currentFolder = GetPathFolder(store, path, false);

		return currentFolder;
	}

	/// <summary>
	/// Does folder exist.
	/// </summary>
	/// <param name="parentFolder">The parent folder to check.</param>
	/// <param name="folderName">The name of the sub-folder.</param>
	/// <returns>Indicates whether the folder exists.</returns>
	public static bool DoesFolderExist(
		MAPIFolder parentFolder, string folderName)
	{
		bool folderExists = false;

		MAPIFolder folder = GetSubFolder(parentFolder, folderName);

		if (folder != null)
		{
			folderExists = true;
		}

		return folderExists;
	}

	/// <summary>
	/// Does folder exist.
	/// </summary>
	/// <param name="store">The PST file store to use.</param>
	/// <param name="path">The full path of the folder to check.</param>
	/// <returns>Indicates whether the folder exists.</returns>
	public static bool DoesFolderExist(Store store, string path)
	{
		bool folderExists = false;

		if (store != null && !string.IsNullOrWhiteSpace(path))
		{
			MAPIFolder currentFolder = store.GetRootFolder();

			string[] parts = GetPathParts(path);

			folderExists = true;

			for (int index = 0; index < parts.Length; index++)
			{
				string part = parts[index];

				if (index == 0)
				{
					string rootFolderName = currentFolder.Name;

					if (part.Equals(
						rootFolderName,
						StringComparison.OrdinalIgnoreCase))
					{
						// root, so skip over
						continue;
					}
				}

				currentFolder = GetSubFolder(currentFolder, part, false);

				if (currentFolder == null)
				{
					folderExists = false;
					break;
				}
			}
		}

		return folderExists;
	}

	/// <summary>
	/// Creates an Outlook folder helper from the supplied session.
	/// </summary>
	/// <param name="outlookSession">The session reference, which must be an
	/// <see cref="OutlookSession"/> instance.</param>
	/// <returns>A helper that uses the supplied session.</returns>
	/// <exception cref="NotSupportedException">
	/// <paramref name="outlookSession"/> is null or is not an
	/// <see cref="OutlookSession"/> instance.
	/// </exception>
	/// <remarks>
	/// The current implementation requires operations not yet exposed by
	/// <see cref="IOutlookSession"/>. Sessions provided by
	/// <see cref="OutlookService"/> satisfy this requirement.
	/// </remarks>
	public static OutlookFolder FromSession(IOutlookSession outlookSession)
	{
		OutlookFolder result;

		if (outlookSession is OutlookSession session)
		{
			result = new(session);
		}
		else
		{
			string message = "OutlookFolder requires a concrete " +
				"OutlookSession instance. Use the session supplied " +
				"by OutlookService.";
			throw new NotSupportedException(message);
		}

		return result;
	}

	/// <summary>
	/// Get the base folder name.
	/// </summary>
	/// <param name="folderPath">The folder path to check.</param>
	/// <returns>The base folder name.</returns>
	public static string GetBaseFolderName(string folderPath)
	{
		string folderName = null;

		if (!string.IsNullOrEmpty(folderPath))
		{
			string[] parts = GetPathParts(folderPath);
#if NET5_0_OR_GREATER
			folderName = parts[^1];
#else
			folderName = parts[parts.Length - 1];
#endif
		}

		return folderName;
	}

	/// <summary>
	/// Get the entry IDs of items the given folder.
	/// </summary>
	/// <param name="folder">The folder to act upon.</param>
	/// <returns>The list of entry IDs.</returns>
	public static IList<string> GetEntryIds(
		MAPIFolder folder)
	{
		IList<string> entryIds = [];

		if (folder != null)
		{
			Items items = folder.Items;
			int count = items.Count;

			for (int index = 1; index <= count; index++)
			{
				dynamic item = items[index];
				OutlookItem contentItem = new(item);

				string synopses = contentItem.Synopses;
				string entryId = item.EntryId;

				string complete = entryId + " - " + synopses;
				entryIds.Add(complete);
			}
		}

		return entryIds;
	}

	/// <summary>
	/// Get the folder's full path.
	/// </summary>
	/// <param name="folder">The folder to check.</param>
	/// <returns>The folder's full path.</returns>
	public static string GetFolderPath(MAPIFolder folder)
	{
		string path = null;

		if (folder != null)
		{
			string storeName = OutlookStore.GetStoreName(folder.Store);
			path = folder.Name;

			do
			{
				folder = GetParent(folder);

				if (folder != null)
				{
					string name = folder.Name;
					path = name + "/" + path;
				}
			}
			while (folder != null);

			path = storeName + "::" + path;
		}

		return path;
	}

	/// <summary>
	/// Get the item's synopses.
	/// </summary>
	/// <param name="mailItem">The MailItem to check.</param>
	/// <returns>The synoses of the item.</returns>
	[Obsolete("Use new OutlookItem(mailItem).Synopses instead.")]
	public static string GetMailItemSynopses(MailItem mailItem)
	{
		OutlookItem outlookItem = new(mailItem);
		string synopses = outlookItem.Synopses;

		return synopses;
	}

	/// <summary>
	/// Get the current folder's parent.
	/// </summary>
	/// <param name="folder">The current folder.</param>
	/// <returns>The parent folder.</returns>
	public static MAPIFolder GetParent(MAPIFolder folder)
	{
		MAPIFolder parent = null;

		if (folder != null && folder.Parent is not null &&
			folder.Parent is MAPIFolder)
		{
			parent = folder.Parent;
		}

		return parent;
	}

	/// <summary>
	/// Get the parent folder of the given path.
	/// </summary>
	/// <param name="store">The PST file store to use.</param>
	/// <param name="folderPath">The folder path to check.</param>
	/// <returns>The parent folder of the given path.</returns>
	public static MAPIFolder GetPathParent(Store store, string folderPath)
	{
		MAPIFolder parent = GetPathFolder(store, folderPath, true);

		return parent;
	}

	/// <summary>
	/// Get senders counts.
	/// </summary>
	/// <param name="path">The current folder path.</param>
	/// <param name="folder">The folder to check.</param>
	/// <param name="sendersCounts">The current counts of senders.</param>
	/// <returns>The count of each sender.</returns>
	[Obsolete("Use GetSendersCount(folder) on an OutlookFolder instance " +
		"instead.")]
	public static IDictionary<string, int> GetSendersCount(
		string path,
		MAPIFolder folder,
		IDictionary<string, int> sendersCounts)
	{
		if (folder != null && sendersCounts != null)
		{
			OutlookService outlook = new();
			OutlookFactory factory = new();
			bool connected = outlook.Connect(factory);

			if (connected == false)
			{
				Log.Error("Unable to Continue");
			}
			else
			{
				OutlookSession outlookSession =
					(OutlookSession)outlook.Session;

				OutlookFolder outlookFolder = new(outlookSession);

				sendersCounts = outlookFolder.GetSendersCount(folder);
			}
		}

		return sendersCounts;
	}

	/// <summary>
	/// Get sub folder from parent.
	/// </summary>
	/// <param name="parentFolder">The parent folder.</param>
	/// <param name="folderName">The new folder name.</param>
	/// <param name="caseSensitive">Indicates whether the check should
	/// be case-sensitive.</param>
	/// <returns>The added folder.</returns>
	public static MAPIFolder GetSubFolder(
		MAPIFolder parentFolder,
		string folderName,
		bool caseSensitive = false)
	{
		MAPIFolder pstFolder = null;

		if (parentFolder != null && !string.IsNullOrWhiteSpace(folderName))
		{
			if (caseSensitive == false)
			{
				try
				{
					pstFolder = parentFolder.Folders[folderName];
				}
				catch (COMException)
				{
				}
			}
			else
			{
				int total = parentFolder.Folders.Count;

				for (int index = 1; index <= total; index++)
				{
					MAPIFolder subFolder = parentFolder.Folders[index];

					if (folderName.Equals(
						subFolder.Name, StringComparison.Ordinal))
					{
						pstFolder = subFolder;
						break;
					}

					Marshal.ReleaseComObject(subFolder);
				}
			}
		}

		return pstFolder;
	}

	/// <summary>
	/// Is deleted folder.
	/// </summary>
	/// <param name="folder">The folder to check.</param>
	/// <returns>Indicates whether this is an system deleted items
	/// folder.</returns>
	public static bool IsDeletedFolder(MAPIFolder folder)
	{
		bool isDeletedFolder = false;

		if (folder != null)
		{
			string name = folder.Name;

			if (DeletedFolders.Contains(name))
			{
				// Only top level folders are reserved
				MAPIFolder parent = GetParent(folder);

				if (parent != null)
				{
					// Check if root folder
					bool isRoot = IsRootFolder(parent);

					if (isRoot == true)
					{
						isDeletedFolder = true;
					}

					Marshal.ReleaseComObject(parent);
				}
			}
		}

		return isDeletedFolder;
	}

	/// <summary>
	/// Indicates whether the given folder is a reserved folder.
	/// </summary>
	/// <param name="folder">The folder to check.</param>
	/// <returns>A value that indicates whether the given folder is a
	/// reserved folder.</returns>
	public static bool IsReservedFolder(MAPIFolder folder)
	{
		bool reserved = false;

		if (folder != null)
		{
			string name = folder.Name;

			if (ReservedFolders.Contains(name))
			{
				// Only top level folders are reserved
				MAPIFolder parent = GetParent(folder);

				if (parent != null)
				{
					bool isRoot = IsRootFolder(parent);

					if (isRoot == true)
					{
						reserved = true;
					}

					Marshal.ReleaseComObject(parent);
				}
			}
			else
			{
				bool isRoot = IsRootFolder(folder);

				if (isRoot == true)
				{
					reserved = true;
				}
			}
		}

		return reserved;
	}

	/// <summary>
	/// Indicates whether the given folder is the root folder.
	/// </summary>
	/// <param name="folder">The folder to check.</param>
	/// <returns>A value that indicates whether the given folder is the
	/// root folder.</returns>
	public static bool IsRootFolder(MAPIFolder folder)
	{
		bool isRootFolder = false;

		if (folder != null)
		{
			if (folder.Parent is null || folder.Parent is not MAPIFolder)
			{
				isRootFolder = true;
			}
		}

		return isRootFolder;
	}

	/// <summary>
	/// Indicates whether the given folder is a top level folder.
	/// </summary>
	/// <param name="folder">The folder to check.</param>
	/// <returns>A value that indicates whether the given folder is a
	/// top level folder.</returns>
	public static bool IsTopLevelFolder(MAPIFolder folder)
	{
		bool topLevel = false;

		if (folder != null)
		{
			MAPIFolder parent = GetParent(folder);

			if (parent != null)
			{
				bool isRoot = IsRootFolder(parent);

				if (isRoot == true)
				{
					topLevel = true;
				}

				Marshal.ReleaseComObject(parent);
			}
			else
			{
				bool isRoot = IsRootFolder(folder);

				if (isRoot == true)
				{
					// Also, include the root
					topLevel = true;
				}
			}
		}

		return topLevel;
	}

	/// <summary>
	/// List the folders.
	/// </summary>
	/// <param name="folderNames">The current list of folder names.</param>
	/// <param name="folderPath">The folder path to check.</param>
	/// <param name="folder">The folder to act upon.</param>
	/// <param name="recurse">Indicates whether to recurse into
	/// sub-folders or not.</param>
	/// <returns>The folders.</returns>
	public static IList<string> ListFolders(
		IList<string> folderNames,
		string folderPath,
		MAPIFolder folder,
		bool recurse)
	{
		if (folderNames != null && folder != null)
		{
			int count = folder.Folders.Count;
			for (int index = 1; index <= count; index++)
			{
				MAPIFolder subFolder = folder.Folders[index];

				string subFolderName = subFolder.Name;

				if (recurse == true)
				{
					string subFolderPath =
						folderPath + "/" + subFolderName;
					folderNames.Add(subFolderPath);

					folderNames = ListFolders(
						folderNames, subFolderPath, subFolder, true);
				}
				else
				{
					folderNames.Add(subFolderName);
				}

				Marshal.ReleaseComObject(subFolder);
			}

			Marshal.ReleaseComObject(folder);
		}

		return folderNames;
	}

	/// <summary>
	/// Normalize the folder name.
	/// </summary>
	/// <param name="folderName">The name of the folder to check.</param>
	/// <returns>The new folder name.</returns>
	/// <remarks>The returned folder name may often be the same as
	/// the given parameter.</remarks>
	public static string NormalizeFolderName(string folderName)
	{
		if (folderName != null)
		{
			foreach (string pattern in DuplicatePatternsInternal)
			{
				if (Regex.IsMatch(folderName, pattern))
				{
					folderName = Regex.Replace(
						folderName,
						pattern,
						string.Empty,
						RegexOptions.ExplicitCapture);
					break;
				}
			}
		}

		return folderName;
	}

	/// <summary>
	/// Normalize folder path with forward slashes.
	/// </summary>
	/// <param name="path">The folder path.</param>
	/// <returns>The normalized folder path.</returns>
	public static string NormalizePath(string path)
	{
		if (!string.IsNullOrWhiteSpace(path))
		{
			path = path.Replace('\\', '/');
		}

		return path;
	}

	/// <summary>
	/// Recurse folders.
	/// </summary>
	/// <param name="folder">The folder to check.</param>
	/// <param name="condition">A conditional to check.</param>
	/// <param name="folderAction">The delegate to act upon.</param>
	/// <returns>A value processed from the delegate.</returns>
	public static int RecurseFolders(
		MAPIFolder folder,
		bool condition,
		FolderAction folderAction)
	{
		int processed = 0;

		if (folder != null && folderAction != null)
		{
			try
			{
				bool isDeletedFolder = IsDeletedFolder(folder);

				// Skip processing of system deleted items folder.
				if (isDeletedFolder == false)
				{
					int folderCount = folder.Folders.Count;

					// Office uses 1 based indexes from VBA.
					// Iterate in reverse order as the group may change.
					for (int index = folderCount; index > 0; index--)
					{
						try
						{
							MAPIFolder subFolder = folder.Folders[index];

							processed += RecurseFolders(
								subFolder, condition, folderAction);

							Marshal.ReleaseComObject(subFolder);
						}
						catch (COMException exception)
						{
							string path = GetFolderPath(folder);

							string message = string.Format(
								CultureInfo.InvariantCulture,
								"Exception at: {0} index: {1}",
								path,
								index.ToString(
									CultureInfo.InvariantCulture));

							Log.Error(message);
							Log.Error(exception.ToString());
						}
					}

					processed += folderAction(folder, condition);
				}
			}
			catch (COMException exception)
			{
				string path = GetFolderPath(folder);

				string message = string.Format(
					CultureInfo.InvariantCulture,
					"Exception at: {0}",
					path);

				Log.Error(message);
				Log.Error(exception.ToString());
			}
		}

		return processed;
	}

	/// <summary>
	/// Recurse folders.
	/// </summary>
	/// <param name="folder">The folder to check.</param>
	/// <param name="condition">A conditional to check.</param>
	/// <param name="folderAction">The delegate to act upon.</param>
	/// <returns>A value processed from the delegate.</returns>
	public static async Task<int> RecurseFoldersAsync(
		MAPIFolder folder,
		bool condition,
		FolderActionAsync folderAction)
	{
		int processed = 0;

		if (folder != null && folderAction != null)
		{
			try
			{
				bool isDeletedFolder = IsDeletedFolder(folder);

				// Skip processing of system deleted items folder.
				if (isDeletedFolder == false)
				{
					int folderCount = folder.Folders.Count;

					// Office uses 1 based indexes from VBA.
					// Iterate in reverse order as the group may change.
					for (int index = folderCount; index > 0; index--)
					{
						try
						{
							MAPIFolder subFolder = folder.Folders[index];

							processed += await RecurseFoldersAsync(
								subFolder,
								condition,
								folderAction).ConfigureAwait(false);

							Marshal.ReleaseComObject(subFolder);
						}
						catch (COMException exception)
						{
							string path = GetFolderPath(folder);

							string message = string.Format(
								CultureInfo.InvariantCulture,
								"Exception at: {0} index: {1}",
								path,
								index.ToString(CultureInfo.InvariantCulture));

							Log.Error(message);
							Log.Error(exception.ToString());
						}
					}

					processed += await folderAction(folder, condition).
						ConfigureAwait(false);
				}
			}
			catch (COMException exception)
			{
				string path = GetFolderPath(folder);

				string message = string.Format(
					CultureInfo.InvariantCulture,
					"Exception at: {0}",
					path);

				Log.Error(message);
				Log.Error(exception.ToString());
			}
		}

		return processed;
	}

	/// <summary>
	/// Remove all empty folders.
	/// </summary>
	/// <param name="folder">The current folder.</param>
	/// <param name="condition">A condition to check for. Currently
	/// unused. Set here to match delegate signature.</param>
	/// <returns>The count of removed folders.</returns>
	public static int RemoveEmptyFolders(
		MAPIFolder folder, bool condition)
	{
		int removedFolders = 0;

		if (folder != null)
		{
			removedFolders =
				RecurseFolders(folder, condition, RemoveEmptyFolder);
		}

		return removedFolders;
	}

	/// <summary>
	/// Remove all empty folders.
	/// </summary>
	/// <param name="folder">The current folder.</param>
	/// <param name="condition">A condition to check for. Currently
	/// unused. Set here to match delegate signature.</param>
	/// <returns>The count of removed folders.</returns>
	public static async Task<int> RemoveEmptyFoldersAsync(
		MAPIFolder folder, bool condition)
	{
		int removedFolders = 0;

		if (folder != null)
		{
			removedFolders = await
				RecurseFoldersAsync(
					folder, condition, RemoveEmptyFolderAsync).
					ConfigureAwait(false);
		}

		return removedFolders;
	}

	/// <summary>
	/// Remove folder from PST store.
	/// </summary>
	/// <param name="folder">The folder to remove.</param>
	/// <param name="subFolderIndex">Ignored, as it can name another folder.
	/// Retained for compatibility.</param>
	/// <param name="force">Whether to force the removal.</param>
	/// <remarks>Removal is permanent. Unlike <see cref="SafeDelete"/>, it
	/// does not move the folder to Deleted Items.</remarks>
	public static void RemoveFolder(
		MAPIFolder folder,
		int subFolderIndex,
		bool force)
	{
		if (folder != null)
		{
			string path = GetFolderPath(folder);

			bool isReserved = IsReservedFolder(folder);

			if (isReserved == false)
			{
				// Perhaps because interaction through COM interop, the count
				// values sometimes seem a bit behind, so pause a little bit
				// before moving on.
				System.Threading.Thread.Sleep(400);

				bool empty = true;
				string message = "Removing empty folder: " + path;

				if (folder.Folders.Count > 0 || folder.Items.Count > 0)
				{
					Log.Warn(
						"Attempting to remove non empty folder: " + path);
					empty = false;
				}

				if (force == true)
				{
					message = "Forcing removal of folder: " + path;
				}

				if (force == true || empty == true)
				{
					Log.Info(message);

					MAPIFolder parentFolder = GetParent(folder);

					if (parentFolder != null)
					{
						RemoveFromParent(parentFolder, folder);
						Marshal.ReleaseComObject(parentFolder);
					}
				}
			}
		}
	}

	/// <summary>
	/// Remove folder from PST store.
	/// </summary>
	/// <param name="path">The path of current folder.</param>
	/// <param name="subFolderIndex">Ignored, as it can name another folder.
	/// Retained for compatibility.</param>
	/// <param name="subFolder">The sub-folder.</param>
	/// <param name="force">Whether to force the removal.</param>
	[Obsolete("Use RemoveFolder(subFolder, subFolderIndex, force) " +
		"instead.")]
	public static void RemoveFolder(
		string path,
		int subFolderIndex,
		MAPIFolder subFolder,
		bool force)
	{
		RemoveFolder(subFolder, subFolderIndex, force);
	}

	/// <summary>
	/// Safely delete the folder.
	/// </summary>
	/// <param name="folder">The folder to delete.</param>
	/// <returns>Indicates whether the folder was actually deleted
	/// or not.</returns>
	/// <remarks>Outlook can return from Delete without deleting, for example
	/// when Deleted Items already holds many folders of the same name. The
	/// removal is therefore confirmed, waiting up to about a second.</remarks>
	public static bool SafeDelete(MAPIFolder folder)
	{
		bool isDeleted = false;

		if (folder != null)
		{
			bool canDelete = CanSafelyDelete(folder);

			if (canDelete == true)
			{
				isDeleted = DeleteAndConfirm(folder);
			}
		}

		return isDeleted;
	}

	/// <summary>
	/// Add folder in safe context.
	/// </summary>
	/// <remarks>If there is a folder already existing with the given
	/// folder name, this method will return that folder.</remarks>
	/// <param name="folderName">The new folder name.</param>
	/// <returns>The added or existing encapsulated folder.</returns>
	public OutlookFolder AddFolder(string folderName)
	{
		OutlookFolder newFolder = null;
		MAPIFolder pstFolder = null;

		if (folder != null && !string.IsNullOrWhiteSpace(folderName))
		{
			pstFolder = GetSubFolder(folder, folderName);

			if (pstFolder == null)
			{
				string parentPath = GetFolderPath(folder);
				Log.Info("At: " + parentPath + " Adding outlook folder: " +
					folderName);

				try
				{
					pstFolder = folder.Folders.Add(folderName);
				}
				catch (COMException exception)
				{
					Log.Warn(exception.ToString());
				}
			}

			if (pstFolder != null)
			{
				newFolder = new(pstFolder);
			}
		}

		return newFolder;
	}

	/// <summary>
	/// Add MSG file as MailItem in folder.
	/// </summary>
	/// <remarks>The caller is responsible for deleting
	/// the object.
	/// <para>Outlook opens the file into the default store's Inbox. If
	/// saving or moving it then fails, it may remain there. It is not deleted;
	/// its location is logged.</para></remarks>
	/// <param name="pstFolder">The folder to add to.</param>
	/// <param name="filePath">The MSG file path.</param>
	/// <returns>The item in the destination folder, or null if it was not
	/// added there.</returns>
	public MailItem AddMsgFile(MAPIFolder pstFolder, string filePath)
	{
		MailItem mailItem = null;

		if (pstFolder != null && !string.IsNullOrWhiteSpace(filePath))
		{
			bool exists = File.Exists(filePath);

			if (exists == true)
			{
				MailItem openedItem = null;

				try
				{
					object rawItem = outlookSession.OpenSharedItem(filePath);

					if (rawItem is MailItem item)
					{
						openedItem = item;

						openedItem.UnRead = false;
						openedItem.Save();

						// Only a moved item counts as added.
						mailItem = openedItem.Move(pstFolder);
					}
				}
				catch (COMException exception)
				{
					Log.Error(exception.ToString());
				}
				finally
				{
					// Also covers failures that propagate to the caller.
					if (mailItem == null && openedItem != null)
					{
						LogItemNotAdded(openedItem);
						Marshal.ReleaseComObject(openedItem);
					}
				}
			}
			else
			{
				Log.Warn("File doesn't exist: " + filePath);
			}
		}

		return mailItem;
	}

	/// <summary>
	/// Get a list of item hashes from the given folder.
	/// </summary>
	/// <param name="folder">The MAPI folder to process.</param>
	/// <returns>A list of item hashes from the given folder.</returns>
	public IDictionary<string, IList<string>> GetItemHashes(
		MAPIFolder folder)
	{
		if (folder != null)
		{
			RecurseFolders(folder, false, GetFolderHashTableCount);
		}

		return storeHashTable;
	}

	/// <summary>
	/// Get senders counts.
	/// </summary>
	/// <param name="folder">The folder to check.</param>
	/// <returns>The count of each sender.</returns>
	public IDictionary<string, int> GetSendersCount(
		MAPIFolder folder)
	{
		if (folder != null)
		{
			RecurseFolders(folder, false, GetFolderSendersCount);
		}

		return sendersCounts;
	}

	/// <summary>
	/// Merge folders.
	/// </summary>
	/// <param name="folder">The current folder.</param>
	/// <param name="dryRun">Indicates whether this is a 'dry run'
	/// or not.</param>
	public void MergeFolders(MAPIFolder folder, bool dryRun)
	{
		if (folder != null)
		{
			RecurseFolders(folder, dryRun, MergeThisFolder);
		}
	}

	/// <summary>
	/// Merge folders.
	/// </summary>
	/// <param name="path">The path of the curent folder.</param>
	/// <param name="folder">The current folder.</param>
	/// <param name="dryRun">Indicates whether this is a 'dry run'
	/// or not.</param>
	[Obsolete("Use MergeFolders(folder, dryRun) instead.")]
	public void MergeFolders(string path, MAPIFolder folder, bool dryRun)
	{
		if (folder != null)
		{
			RecurseFolders(folder, dryRun, MergeThisFolder);
		}
	}

	/// <summary>
	/// Merge folders.
	/// </summary>
	/// <param name="folder">The current folder.</param>
	/// <param name="dryRun">Indicates whether this is a 'dry run'
	/// or not.</param>
	/// <returns>A <see cref="Task"/> representing the asynchronous
	/// operation.</returns>
	public async Task MergeFoldersAsync(MAPIFolder folder, bool dryRun)
	{
		if (folder != null)
		{
			await RecurseFoldersAsync(
				folder, dryRun, MergeThisFolderAsync).
				ConfigureAwait(false);
		}
	}

	/// <summary>
	/// Move the folder contents.
	/// </summary>
	/// <param name="source">The source folder.</param>
	/// <param name="destination">The destination folder.</param>
	public void MoveFolderContents(
		MAPIFolder source, MAPIFolder destination)
	{
		if (source != null && destination != null)
		{
			string destinationPath = GetFolderPath(destination);

			string sourceName = source.Name;
			string destinationName = destination.Name;

			LogFormatMessage.Info(
				"{0}: Merging {1} into {2}",
				destinationPath,
				sourceName,
				destinationName);

			ItemsIterator(
				source,
				destination,
				OutlookItem.Move,
				"Moving Items from: ");
			MoveSubFolders(source, destination);
		}
	}

	/// <summary>
	/// Move the folder contents.
	/// </summary>
	/// <param name="path">Path of parent folder.</param>
	/// <param name="source">The source folder.</param>
	/// <param name="destination">The destination folder.</param>
	[Obsolete("Use MoveFolderContents(source, destination) instead.")]
	public void MoveFolderContents(
		string path, MAPIFolder source, MAPIFolder destination)
	{
		MoveFolderContents(source, destination);
	}

	/// <summary>
	/// Move the folder contents.
	/// </summary>
	/// <param name="source">The source folder.</param>
	/// <param name="destination">The destination folder.</param>
	/// <returns>A <see cref="Task"/> representing the asynchronous
	/// operation.</returns>
	public async Task MoveFolderContentsAsync(
		MAPIFolder source, MAPIFolder destination)
	{
		if (source != null && destination != null)
		{
			string destinationPath = GetFolderPath(destination);

			string sourceName = source.Name;
			string destinationName = destination.Name;

			LogFormatMessage.Info(
				"{0}: Merging {1} into {2}",
				destinationPath,
				sourceName,
				destinationName);

			await ItemsIteratorAsync(
				source,
				destination,
				OutlookItem.MoveAsync,
				"Moving Items from: ").
				ConfigureAwait(false);

			await MoveSubFoldersAsync(source, destination).
				ConfigureAwait(false);
		}
	}

	/// <summary>
	/// Remove duplicates items from the given folder.
	/// </summary>
	/// <param name="folder">The MAPI folder to process.</param>
	/// <param name="dryRun">Indicates whether this is a 'dry run'
	/// or not.</param>
	/// <returns>The total count of duplicates removed.</returns>
	public int RemoveDuplicates(MAPIFolder folder, bool dryRun)
	{
		if (folder != null)
		{
			RemovedDuplicates = RecurseFolders(
				folder, dryRun, RemoveDuplicatesFromThisFolder);
		}

		return RemovedDuplicates;
	}

	/// <summary>
	/// Remove duplicates items from the given folder.
	/// </summary>
	/// <param name="path">The path of the curent folder.</param>
	/// <param name="folder">The MAPI folder to process.</param>
	/// <param name="dryRun">Indicates whether this is a 'dry run'
	/// or not.</param>
	/// <returns>The total count of duplicates removed.</returns>
	[Obsolete("Use RemoveDuplicates(folder, dryRun) instead.")]
	public int RemoveDuplicates(
		string path, MAPIFolder folder, bool dryRun)
	{
		return RemoveDuplicates(folder, dryRun);
	}

	/// <summary>
	/// Remove duplicates items from the given folder.
	/// </summary>
	/// <param name="folder">The MAPI folder to process.</param>
	/// <param name="dryRun">Indicates whether this is a 'dry run'
	/// or not.</param>
	/// <returns>The total count of duplicates removed.</returns>
	public async Task<int> RemoveDuplicatesAsync(
		MAPIFolder folder, bool dryRun)
	{
		if (folder != null)
		{
			RemovedDuplicates = await RecurseFoldersAsync(
				folder, dryRun, RemoveDuplicatesFromThisFolderAsync).
					ConfigureAwait(false);
		}

		return RemovedDuplicates;
	}

	/// <summary>
	/// Exports mail in the selected folder to EML files.
	/// </summary>
	/// <param name="folder">The existing source folder.</param>
	/// <param name="directory">The output directory.</param>
	/// <returns>True if no item failed. Non-mail items and existing exports
	/// are skipped.</returns>
	internal static bool ExportEml(MAPIFolder folder, string directory)
	{
		bool result = false;

		int exported = 0;
		int failed = 0;
		int skipped = 0;
		Items items = folder.Items;

		try
		{
			int count = items.Count;

			for (int index = 1; index <= count; index++)
			{
				ProcessedState itemResult = ExportItem(items, index, directory);

				if (itemResult == ProcessedState.Succeeded)
				{
					exported++;
				}
				else if (itemResult == ProcessedState.Skipped)
				{
					skipped++;
				}
				else if (itemResult == ProcessedState.Failed)
				{
					failed++;
				}
			}
		}
		finally
		{
			Marshal.ReleaseComObject(items);
		}

		string summary = "Export Complete - " +
			$"Exported: {exported}; skipped: {skipped}; failed: {failed}.";
		Log.Info(summary);

		if (failed == 0)
		{
			result = true;
		}

		return result;
	}

	/// <summary>
	/// Finds a folder without creating missing path components.
	/// </summary>
	/// <param name="store">The source store.</param>
	/// <param name="path">The root-relative or root-prefixed folder
	/// path.</param>
	/// <returns>The acquired folder, which the caller must release.</returns>
	internal static MAPIFolder GetExistingFolder(
		Store store, string path)
	{
		MAPIFolder folder = store.GetRootFolder();
		try
		{
			string[] parts = GetPathParts(path);
			for (int index = 0; index < parts.Length; index++)
			{
				string part = parts[index];
				if (index == 0 && part.Equals(
					folder.Name, StringComparison.OrdinalIgnoreCase) == true)
				{
					continue;
				}

				MAPIFolder next;
				Folders folders = folder.Folders;
				try
				{
					next = folders[part];
				}
				finally
				{
					Marshal.ReleaseComObject(folders);
				}

				Marshal.ReleaseComObject(folder);
				folder = next;
			}
		}
		catch
		{
			Marshal.ReleaseComObject(folder);
			throw;
		}

		return folder;
	}

	private static IDictionary<string, IList<string>> AddHashToTable(
		IDictionary<string, IList<string>> hashTable,
		string hash,
		string entryId)
	{
		if (!string.IsNullOrEmpty(hash))
		{
			bool keyExists = hashTable.ContainsKey(hash);

			if (keyExists == true)
			{
				IList<string> bucket = hashTable[hash];
				bucket.Add(entryId);
			}
			else
			{
				List<string> bucket = [];
				bucket.Add(entryId);

				hashTable.Add(hash, bucket);
			}
		}

		return hashTable;
	}

	private static bool CanSafelyDelete(MAPIFolder folder)
	{
		bool canDelete = false;

		if (folder.Folders.Count == 0 && folder.Items.Count == 0)
		{
			bool isReservedFolder = IsReservedFolder(folder);

			if (isReservedFolder == true)
			{
				string name = folder.Name;
				Log.Warn("Not deleting reserved folder: " +
					name);
			}
			else
			{
				canDelete = true;
			}
		}

		return canDelete;
	}

	private static bool DeleteAndConfirm(MAPIFolder folder)
	{
		bool isDeleted = true;
		MAPIFolder parent = GetParent(folder);
		string name = folder.Name;

		folder.Delete();

		if (parent != null)
		{
			isDeleted = WaitForRemoval(parent, name);

			if (isDeleted == false)
			{
				string parentPath = GetFolderPath(parent);
				Log.Warn("At: " + parentPath +
					" Outlook did not delete folder: " + name);
			}

			Marshal.ReleaseComObject(parent);
		}

		return isDeleted;
	}

	private static bool DoesSiblingFolderExist(
		MAPIFolder folder, string folderName)
	{
		bool folderExists = false;
		MAPIFolder parentFolder = GetParent(folder);

		if (parentFolder != null)
		{
			folderExists = DoesFolderExist(parentFolder, folderName);

			Marshal.ReleaseComObject(parentFolder);
		}

		return folderExists;
	}

	private static ProcessedState ExportItem(
		Items items, int index, string directory)
	{
		ProcessedState result = ProcessedState.Unknown;
		object item = null;

		try
		{
			item = items[index];

			if (item is MailItem mail)
			{
				OutlookMail message = new(mail);
				bool written = message.ExportEml(directory);

				if (written == true)
				{
					result = ProcessedState.Succeeded;
				}
				else
				{
					result = ProcessedState.Skipped;
				}
			}
			else
			{
				result = ProcessedState.Skipped;
			}
		}
		catch (System.Exception exception) when
		(
			exception is ArgumentException ||
			exception is COMException ||
			exception is FormatException ||
			exception is IOException ||
			exception is NotSupportedException ||
			exception is UnauthorizedAccessException)
		{
			result = ProcessedState.Failed;
			Log.Error("Cannot export item " + index + ": " + exception);
		}
		finally
		{
			if (item != null)
			{
				Marshal.ReleaseComObject(item);
			}
		}

		return result;
	}

	private static int GetFolderIndex(Folders folders, string entryId)
	{
		int folderIndex = 0;
		int count = folders.Count;

		// Office uses 1 based indexes from VBA.
		for (int index = 1; index <= count; index++)
		{
			MAPIFolder candidate = folders[index];
			string candidateId = candidate.EntryID;

			Marshal.ReleaseComObject(candidate);

			if (entryId.Equals(candidateId, StringComparison.OrdinalIgnoreCase))
			{
				folderIndex = index;
				break;
			}
		}

		return folderIndex;
	}

	private static MAPIFolder GetPathFolder(
		Store store, string path, bool justParent)
	{
		MAPIFolder currentFolder = null;

		if (store != null)
		{
			currentFolder = store.GetRootFolder();

			// If no folder path given, start with the root folder.
			if (!string.IsNullOrWhiteSpace(path))
			{
				string[] parts = GetPathParts(path);

				int maxParts = parts.Length;

				if (justParent == true)
				{
					maxParts = parts.Length - 1;
				}

				for (int index = 0; index < maxParts; index++)
				{
					string part = parts[index];

					if (index == 0)
					{
						string rootFolderName = currentFolder.Name;

						if (part.Equals(
							rootFolderName,
							StringComparison.OrdinalIgnoreCase))
						{
							// root, so skip over
							continue;
						}
					}

					currentFolder = AddFolder(currentFolder, part);
				}
			}
		}

		return currentFolder;
	}

	private static string[] GetPathParts(string path)
	{
		path = RemoveStoreFromPath(path);

		char[] charSeparators = ['\\', '/'];
		string[] parts = path.Split(
			charSeparators, StringSplitOptions.RemoveEmptyEntries);

		return parts;
	}

	private static void ItemsIterator(
		MAPIFolder source,
		ItemIteratorAction itemAction,
		string messageTemplate)
	{
		Items items = source.Items;

		int ascendingCount = 1;

		// Office uses 1 based indexes from VBA.
		// Iterate in reverse order as the group may change.
		for (int index = items.Count; index > 0; index--)
		{
			try
			{
				object item = items[index];

				LogItemCount(messageTemplate, ascendingCount);

				OutlookItem contentItem = new(item);
				itemAction(item);

				ascendingCount++;
			}
			catch (COMException exception)
			{
				LogIteratorException(exception, source, index);
			}
		}
	}

	private static void ItemsIterator(
		MAPIFolder source,
		MAPIFolder destination,
		ItemActionMove itemAction,
		string messageTemplate)
	{
		Items items = source.Items;

		int ascendingCount = 1;

		// Office uses 1 based indexes from VBA.
		// Iterate in reverse order as the group may change.
		for (int index = items.Count; index > 0; index--)
		{
			try
			{
				object item = items[index];

				LogItemCount(messageTemplate, ascendingCount);

				itemAction(item, destination);

				ascendingCount++;
			}
			catch (COMException exception)
			{
				LogIteratorException(exception, source, index);
			}
		}
	}

	private static async Task ItemsIteratorAsync(
		MAPIFolder source,
		ItemIteratorActionAsync itemAction,
		string messageTemplate)
	{
		Items items = source.Items;

		int ascendingCount = 1;

		// Office uses 1 based indexes from VBA.
		// Iterate in reverse order as the group may change.
		for (int index = items.Count; index > 0; index--)
		{
			try
			{
				object item = items[index];

				LogItemCount(messageTemplate, ascendingCount);

				await itemAction(item).ConfigureAwait(false);

				ascendingCount++;
			}
			catch (COMException exception)
			{
				LogIteratorException(exception, source, index);
			}
		}
	}

	private static async Task ItemsIteratorAsync(
		MAPIFolder source,
		MAPIFolder destination,
		ItemActionMoveAsync itemAction,
		string messageTemplate)
	{
		Items items = source.Items;

		int ascendingCount = 1;

		// Office uses 1 based indexes from VBA.
		// Iterate in reverse order as the group may change.
		for (int index = items.Count; index > 0; index--)
		{
			try
			{
				object item = items[index];

				LogItemCount(messageTemplate, ascendingCount);

				await itemAction(item, destination).ConfigureAwait(false);

				ascendingCount++;
			}
			catch (COMException exception)
			{
				LogIteratorException(exception, source, index);
			}
		}
	}

	private static void LogItemCount(
		string messageTemplate, int ascendingCount)
	{
		int sectionIndicator = ascendingCount % 100;

		if (ascendingCount == 1 || sectionIndicator == 0)
		{
			string ascendingCountText = ascendingCount.ToString(
				CultureInfo.InvariantCulture);

			string message = messageTemplate + ascendingCountText;

			Log.Info(message);
		}
	}

	private static void LogItemNotAdded(MailItem item)
	{
		string location = "unknown";
		string entryId = "unknown";
		string subject = "unknown";

		try
		{
			// In this order, so a failure still logs what was already read.
			entryId = item.EntryID;
			subject = item.Subject;

			MAPIFolder parent = item.Parent as MAPIFolder;

			if (parent != null)
			{
				location = GetFolderPath(parent);
				Marshal.ReleaseComObject(parent);
			}
		}
		catch (System.Exception exception) when
			(exception is COMException ||
			exception is InvalidCastException ||
			exception is UnauthorizedAccessException)
		{
			// This runs while handling a failure, so must not replace it.
			Log.Warn(exception.ToString());
		}

		const string template =
			"Message not added to the destination folder. It was not " +
			"deleted and may remain at: {0} Entry ID: {1} Subject: {2}";

		string message = string.Format(
			CultureInfo.InvariantCulture,
			template,
			location,
			entryId,
			subject);

		Log.Error(message);
	}

	private static void LogIteratorException(
		COMException exception, MAPIFolder source, int index)
	{
		string path = GetFolderPath(source);

		string indexText =
			index.ToString(CultureInfo.InvariantCulture);

		string message = string.Format(
			CultureInfo.InvariantCulture,
			"Exception at: {0} index: {1}",
			path,
			indexText);

		Log.Error(message);
		Log.Error(exception.ToString());
	}

	private static bool MergeDeletedItemsFolder(
		MAPIFolder folder, bool dryRun)
	{
		bool removed = false;
		string name = folder.Name;

		if (DeletedFolders.Contains(name))
		{
			if (dryRun == true)
			{
				removed = CanSafelyDelete(folder);

				if (removed == true)
				{
					string path = GetFolderPath(folder);
					Log.Info("At: " + path + " WOULD delete empty folder");
				}
			}
			else
			{
				removed = SafeDelete(folder);
			}
		}

		return removed;
	}

	private static int RemoveEmptyFolder(MAPIFolder folder, bool condition)
	{
		int count = 0;
		bool isDeleted = SafeDelete(folder);

		if (isDeleted == true)
		{
			count = 1;
		}

		return count;
	}

	private static Task<int> RemoveEmptyFolderAsync(
		MAPIFolder folder, bool condition)
	{
		int count = 0;
		bool isDeleted = SafeDelete(folder);

		if (isDeleted == true)
		{
			count = 1;
		}

		return Task.FromResult(count);
	}

	private static void RemoveFromParent(MAPIFolder parent, MAPIFolder folder)
	{
		string entryId = folder.EntryID;
		Folders siblings = parent.Folders;

		try
		{
			// Remove is permanent, so find and remove within one collection
			// rather than trusting an index obtained earlier.
			int index = GetFolderIndex(siblings, entryId);

			if (index > 0)
			{
				siblings.Remove(index);
			}
			else
			{
				string parentPath = GetFolderPath(parent);
				Log.Warn("At: " + parentPath +
					" Folder to remove was not found: " + folder.Name);
			}
		}
		finally
		{
			Marshal.ReleaseComObject(siblings);
		}
	}

	private static string RemoveStoreFromPath(string path)
	{
#if NET5_0_OR_GREATER
		if (path.Contains("::", StringComparison.OrdinalIgnoreCase))
#else
		if (path.Contains("::"))
#endif
		{
			int position = path.IndexOf(
				"::", StringComparison.OrdinalIgnoreCase);
			position += 2;

#if NET5_0_OR_GREATER
			path = path[position..];
#else
			path = path.Substring(position);
#endif
		}

		return path;
	}

	private static bool WaitForRemoval(MAPIFolder parent, string name)
	{
		// Delete neither throws when it fails nor always updates immediately.
		const int maximumAttempts = 20;
		const int delayMilliseconds = 50;

		bool removed = false;

		for (int attempt = 1; attempt <= maximumAttempts; attempt++)
		{
			MAPIFolder remaining = GetSubFolder(parent, name);

			if (remaining == null)
			{
				removed = true;
				break;
			}

			Marshal.ReleaseComObject(remaining);

			if (attempt < maximumAttempts)
			{
				System.Threading.Thread.Sleep(delayMilliseconds);
			}
		}

		return removed;
	}

	private void AddItemHashToTable(object item)
	{
		string entryId = null;

		switch (item)
		{
			case AppointmentItem appointmentItem:
				entryId = appointmentItem.EntryID;
				break;
			case ContactItem contactItem:
				entryId = contactItem.EntryID;
				break;
			case MailItem mailItem:
				entryId = mailItem.EntryID;
				break;
			default:
				Log.Info("Ignoring item of non-supported type");
				break;
		}

		if (entryId != null)
		{
			OutlookItem outlookItem = new(item);

			string hash = outlookItem.Hash;

			storeHashTable =
				AddHashToTable(storeHashTable, hash, entryId);

			Marshal.ReleaseComObject(item);
		}
	}

	private async Task AddItemHashToTableAsync(object item)
	{
		string entryId = null;

		switch (item)
		{
			case AppointmentItem appointmentItem:
				entryId = appointmentItem.EntryID;
				break;
			case ContactItem contactItem:
				entryId = contactItem.EntryID;
				break;
			case MailItem mailItem:
				entryId = mailItem.EntryID;
				break;
			default:
				Log.Info("Ignoring item of non-supported type");
				break;
		}

		if (entryId != null)
		{
			OutlookItem outlookItem = new(item);

			string hash = outlookItem.Hash;
			await OutlookItem.GetHashAsync(item).
				ConfigureAwait(false);

			storeHashTable =
				AddHashToTable(storeHashTable, hash, entryId);

			Marshal.ReleaseComObject(item);
		}
	}

	private void AddSenderCount(object item)
	{
		switch (item)
		{
			case MailItem mailItem:
				string sender = mailItem.SenderEmailAddress;

				if (!string.IsNullOrWhiteSpace(sender))
				{
					if (sendersCounts.TryGetValue(sender, out int counts))
					{
						counts++;
						sendersCounts[sender] = counts;
					}
					else
					{
						sendersCounts.Add(sender, 1);
					}
				}
				else
				{
					string subject = mailItem.Subject;
					Log.Warn(
						"Item has no sender - subject:" + subject);
				}

				Marshal.ReleaseComObject(mailItem);
				break;
			default:
				Log.Info("Ignoring item of non-MailItem type: ");
				break;
		}
	}

	private void CheckForDuplicateFolders(MAPIFolder folder, bool dryRun)
	{
		string folderName = folder.Name;

		string newFolderName = NormalizeFolderName(folderName);

		if (!folderName.Equals(
			newFolderName, StringComparison.OrdinalIgnoreCase))
		{
			MergeDuplicateFolder(folder, newFolderName, dryRun);
		}
	}

	private async Task CheckForDuplicateFoldersAsync(
		MAPIFolder folder, bool dryRun)
	{
		string folderName = folder.Name;

		string newFolderName = NormalizeFolderName(folderName);

		if (!folderName.Equals(
			newFolderName, StringComparison.OrdinalIgnoreCase))
		{
			await MergeDuplicateFolderAsync(
				folder, newFolderName, dryRun).ConfigureAwait(false);
		}
	}

	private int DeleteDuplicates(
		Store store, IList<string> duplicateSet, bool dryRun)
	{
		string keeper = duplicateSet[0];
		duplicateSet.RemoveAt(0);

		// Count only the ones to remove.
		int removeDuplicates = duplicateSet.Count;

		object mapiItem = outlookSession.GetItemFromId(keeper);

		OutlookItem outlookItem = new(mapiItem);
		string keeperSynopses = outlookItem.Synopses;

		string message = string.Format(
			CultureInfo.InvariantCulture,
			"{0} Duplicates Found for: ",
			removeDuplicates.ToString(CultureInfo.InvariantCulture));

		LogFormatMessage.Info(
			"{0} {1}",
			message,
			keeperSynopses);

		OutlookStore outlookStore = new(store);

		foreach (string duplicateId in duplicateSet)
		{
			OutlookItem.DeleteDuplicate(
				outlookStore, duplicateId, keeperSynopses, dryRun);
		}

		return removeDuplicates;
	}

	private IDictionary<string, IList<string>> GetFolderHashTable(
		MAPIFolder folder)
	{
		if (folder != null)
		{
			string path = GetFolderPath(folder);

			Items items = folder.Items;
			int total = items.Count;

			Log.Info("Checking for duplicates at: " + path +
				" Total items: " + total);

			// Reset for each folder.
			storeHashTable = new Dictionary<string, IList<string>>();

			ItemsIterator(
				folder,
				AddItemHashToTable,
				"Getting Item Hashes from: ");
		}

		return storeHashTable;
	}

	private async Task<IDictionary<string, IList<string>>>
		GetFolderHashTableAsync(MAPIFolder folder)
	{
		if (folder != null)
		{
			string path = GetFolderPath(folder);

			Items items = folder.Items;
			int total = items.Count;

			Log.Info("Checking for duplicates at: " + path +
				" Total items: " + total);

			// Reset for each folder.
			storeHashTable = new Dictionary<string, IList<string>>();

			await ItemsIteratorAsync(
				folder,
				AddItemHashToTableAsync,
				"Getting Item Hashes from: ").ConfigureAwait(false);
		}

		return storeHashTable;
	}

	private int GetFolderHashTableCount(
		MAPIFolder folder, bool condition = false)
	{
		int hashTableCount = 0;

		IDictionary<string, IList<string>> hashTable =
			GetFolderHashTable(folder);

		if (hashTable != null)
		{
			hashTableCount = hashTable.Count;
		}

		return hashTableCount;
	}

	private int GetFolderSendersCount(
		MAPIFolder folder, bool condition = false)
	{
		if (folder != null)
		{
			ItemsIterator(
				folder,
				AddSenderCount,
				"Getting Item Senders Count from: ");
		}

		return sendersCounts.Count;
	}

	private void MergeDuplicateFolder(
		MAPIFolder folder,
		string newFolderName,
		bool dryRun)
	{
		bool folderExists = DoesSiblingFolderExist(folder, newFolderName);

		string source = folder.Name;

		if (folderExists == true)
		{
			if (dryRun == true)
			{
				Log.Info(
					"WOULD merge " + source + " into " + newFolderName);
			}
			else
			{
				MAPIFolder parentFolder = GetParent(folder);

				if (parentFolder != null)
				{
					// Move items
					MAPIFolder destination =
						parentFolder.Folders[newFolderName];

					MoveFolderContents(folder, destination);

					// Once all the items have been moved,
					// remove the folder.
					SafeDelete(folder);
				}
			}
		}
		else
		{
			if (dryRun == true)
			{
				Log.Info("WOULD move " + source + " to " + newFolderName);
			}
			else
			{
				try
				{
					Log.Info("Moving " + source + " to " + newFolderName);
					folder.Name = newFolderName;
				}
				catch (COMException)
				{
					string message = string.Format(
						CultureInfo.InvariantCulture,
						"Failed renaming {0} to {1} with COMException",
						folder.Name,
						newFolderName);
					Log.Error(message);
				}
			}
		}
	}

	private async Task MergeDuplicateFolderAsync(
		MAPIFolder folder,
		string newFolderName,
		bool dryRun)
	{
		bool folderExists = DoesSiblingFolderExist(folder, newFolderName);

		string source = folder.Name;

		if (folderExists == true)
		{
			if (dryRun == true)
			{
				Log.Info(
					"WOULD merge " + source + " into " + newFolderName);
			}
			else
			{
				MAPIFolder parentFolder = GetParent(folder);

				if (parentFolder != null)
				{
					// Move items
					MAPIFolder destination =
						parentFolder.Folders[newFolderName];

					await MoveFolderContentsAsync(folder, destination).
						ConfigureAwait(false);

					// Once all the items have been moved,
					// remove the folder.
					SafeDelete(folder);
				}
			}
		}
		else
		{
			if (dryRun == true)
			{
				Log.Info("WOULD move " + source + " to " + newFolderName);
			}
			else
			{
				try
				{
					Log.Info("Moving " + source + " to " + newFolderName);
					folder.Name = newFolderName;
				}
				catch (COMException)
				{
					string message = string.Format(
						CultureInfo.InvariantCulture,
						"Failed renaming {0} to {1} with COMException",
						folder.Name,
						newFolderName);
					Log.Error(message);
				}
			}
		}
	}

	private void MergeFolderWithParent(MAPIFolder folder, bool dryRun)
	{
		string name = folder.Name;
		MAPIFolder parent = GetParent(folder);

		if (parent != null)
		{
			string path = GetFolderPath(folder);

			if (dryRun == true)
			{
				Log.Info(
					"At: " + path + " WOULD Move into parent: " + name);
			}
			else
			{
				Log.Info("At: " + path + " Moving into parent: " + name);

				MoveFolderContents(folder, parent);

				// Once all the items have been moved,
				// now remove the folder.
				SafeDelete(folder);
			}
		}
	}

	private async Task MergeFolderWithParentAsync(
		MAPIFolder folder, bool dryRun)
	{
		string name = folder.Name;
		MAPIFolder parent = GetParent(folder);

		if (parent != null)
		{
			string path = GetFolderPath(folder);

			if (dryRun == true)
			{
				Log.Info(
					"At: " + path + " WOULD Move into parent: " + name);
			}
			else
			{
				Log.Info("At: " + path + " Moving into parent: " + name);

				await MoveFolderContentsAsync(folder, parent).
					ConfigureAwait(false);

				// Once all the items have been moved,
				// now remove the folder.
				SafeDelete(folder);
			}
		}
	}

	private int MergeThisFolder(MAPIFolder folder, bool dryRun)
	{
		int processed = 0;
		CheckForDuplicateFolders(folder, dryRun);

		bool removed = MergeDeletedItemsFolder(folder, dryRun);

		if (removed == false)
		{
			bool topLevel = IsTopLevelFolder(folder);

			if (topLevel == false)
			{
				string name = folder.Name;
				MAPIFolder parent = GetParent(folder);

				if (parent != null)
				{
					string parentName = parent.Name;

					if (parentName.Equals(
						name, StringComparison.OrdinalIgnoreCase))
					{
						MergeFolderWithParent(folder, dryRun);
						processed = 1;
					}
				}
			}
		}
		else
		{
			processed = 1;
		}

		return processed;
	}

	private async Task<int> MergeThisFolderAsync(
		MAPIFolder folder, bool dryRun)
	{
		int processed = 0;
		await CheckForDuplicateFoldersAsync(folder, dryRun).
			ConfigureAwait(false);

		bool removed = MergeDeletedItemsFolder(folder, dryRun);

		if (removed == false)
		{
			bool topLevel = IsTopLevelFolder(folder);

			if (topLevel == false)
			{
				string name = folder.Name;
				MAPIFolder parent = GetParent(folder);

				if (parent != null)
				{
					string parentName = parent.Name;

					if (parentName.Equals(
						name, StringComparison.OrdinalIgnoreCase))
					{
						await MergeFolderWithParentAsync(
							folder, dryRun).ConfigureAwait(false);
						processed = 1;
					}
				}
			}
		}
		else
		{
			processed = 1;
		}

		return processed;
	}

	private void MoveSubFolders(MAPIFolder source, MAPIFolder destination)
	{
		// Office uses 1 based indexes from VBA.
		// Iterate in reverse order as the group may change.
		for (int index = source.Folders.Count; index > 0; index--)
		{
			MAPIFolder subFolder = source.Folders[index];

			MoveFolder(subFolder, destination, index);
		}
	}

	private async Task MoveSubFoldersAsync(
		MAPIFolder source, MAPIFolder destination)
	{
		// Office uses 1 based indexes from VBA.
		// Iterate in reverse order as the group may change.
		for (int index = source.Folders.Count; index > 0; index--)
		{
			MAPIFolder subFolder = source.Folders[index];

			await MoveFolderAsync(subFolder, destination, index).
				ConfigureAwait(false);
		}
	}

	private void MoveFolder(
		MAPIFolder source, MAPIFolder destinationParent, int index)
	{
		string destinationParentPath = GetFolderPath(destinationParent);

		string destinationName = destinationParent.Name;

		string name = source.Name;
		MAPIFolder destinationSubFolder =
			GetSubFolder(destinationParent, name);

		if (destinationSubFolder == null)
		{
			// Folder doesn't already exist, so just move it.
			LogFormatMessage.Info(
				"at: {0} Moving {1} to {2}",
				destinationParentPath,
				name,
				destinationName);

			try
			{
				// In some rare occasions, the folder is actually already
				// deleted, but isn't acknowledged in time, but by the
				// time the process gets to here, it seems deleted. Thus,
				// trying to move the folder is going to cause an
				// exception.  Just catch it and move on.
				source.MoveTo(destinationParent);
			}
			catch (COMException exception)
			{
				Log.Warn(exception.ToString());
			}
		}
		else
		{
			// Folder exists, so if just moving it, it will get
			// renamed something FolderName (2), so need to merge.
			string subPath = destinationParentPath + "/" + source.Name;

			LogFormatMessage.Info(
				"at: {0} Merging {1} to {2}",
				subPath,
				name,
				destinationName);

			MoveFolderContents(source, destinationSubFolder);

			// Once all the items have been moved,
			// now remove the folder.
			RemoveFolder(source, index, false);
		}
	}

	private async Task MoveFolderAsync(
		MAPIFolder source, MAPIFolder destinationParent, int index)
	{
		string destinationParentPath = GetFolderPath(destinationParent);

		string destinationName = destinationParent.Name;

		string name = source.Name;
		MAPIFolder destinationSubFolder =
			GetSubFolder(destinationParent, name);

		if (destinationSubFolder == null)
		{
			// Folder doesn't already exist, so just move it.
			LogFormatMessage.Info(
				"at: {0} Moving {1} to {2}",
				destinationParentPath,
				name,
				destinationName);

			try
			{
				// In some rare occasions, the folder is actually already
				// deleted, but isn't acknowledged in time, but by the
				// time the process gets to here, it seems deleted. Thus,
				// trying to move the folder is going to cause an
				// exception.  Just catch it and move on.
				source.MoveTo(destinationParent);
			}
			catch (COMException exception)
			{
				Log.Warn(exception.ToString());
			}
		}
		else
		{
			// Folder exists, so if just moving it, it will get
			// renamed something FolderName (2), so need to merge.
			string subPath = destinationParentPath + "/" + source.Name;

			LogFormatMessage.Info(
				"at: {0} Merging {1} to {2}",
				subPath,
				name,
				destinationName);

			await MoveFolderContentsAsync(source, destinationSubFolder).
				ConfigureAwait(false);

			// Once all the items have been moved,
			// now remove the folder.
			RemoveFolder(source, index, false);
		}
	}

	private int RemoveDuplicatesFromThisFolder(
		MAPIFolder folder, bool dryRun)
	{
		int removedDuplicates = 0;

		IDictionary<string, IList<string>> hashTable =
			GetFolderHashTable(folder);

		IEnumerable<KeyValuePair<string, IList<string>>> duplicatesRaw =
			storeHashTable.Where(p => p.Value.Count > 1);

		ReadOnlyCollection<KeyValuePair<string, IList<string>>>
			duplicates = duplicatesRaw.ToList().AsReadOnly();

		if (duplicates.Count > 0)
		{
			string path = GetFolderPath(folder);
			Log.Info("Duplicates found at: " + path);
		}

		foreach (KeyValuePair<string, IList<string>> duplicateSet in
			duplicates)
		{
			removedDuplicates +=
				DeleteDuplicates(folder.Store, duplicateSet.Value, dryRun);
		}

		Marshal.ReleaseComObject(folder);

		return removedDuplicates;
	}

	private async Task<int> RemoveDuplicatesFromThisFolderAsync(
		MAPIFolder folder, bool dryRun)
	{
		int duplicateCount = 0;

		IDictionary<string, IList<string>> hashTable =
			await GetFolderHashTableAsync(folder).ConfigureAwait(false);

		IEnumerable<KeyValuePair<string, IList<string>>> duplicatesRaw =
			hashTable.Where(p => p.Value.Count > 1);

		ReadOnlyCollection<KeyValuePair<string, IList<string>>>
			duplicates = duplicatesRaw.ToList().AsReadOnly();

		if (duplicates.Count > 0)
		{
			string path = GetFolderPath(folder);
			Log.Info("Duplicates found at: " + path);
		}

		foreach (KeyValuePair<string, IList<string>> duplicateSet in
			duplicates)
		{
			duplicateCount +=
				DeleteDuplicates(folder.Store, duplicateSet.Value, dryRun);
		}

		Marshal.ReleaseComObject(folder);

		return duplicateCount;
	}
}
