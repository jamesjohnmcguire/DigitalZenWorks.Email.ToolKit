/////////////////////////////////////////////////////////////////////////////
// <copyright file="OutlookSession.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit;

using System;
using System.IO;
using System.Runtime.InteropServices;
using global::Common.Logging;
using Microsoft.Office.Interop.Outlook;

/// <summary>
/// Represents an Outlook session and provides methods to interact with Outlook
/// folders, items, and stores.
/// </summary>
public class OutlookSession : IOutlookSession
{
	private static readonly ILog Log = LogManager.GetLogger(
		System.Reflection.MethodBase.GetCurrentMethod()!.DeclaringType);

	private readonly NameSpace? session;

	/// <summary>
	/// Initializes a new instance of the <see cref="OutlookSession"/> class.
	/// </summary>
	/// <param name="session">The Outlook session.</param>
	public OutlookSession(NameSpace? session)
	{
		this.session = session;
	}

	/// <summary>
	/// Gets a folder from its entry id and store id.
	/// </summary>
	/// <param name="entryId">The entry id of the folder.</param>
	/// <param name="storeId">The store id of the folder.</param>
	/// <returns>The folder if found; otherwise, null.</returns>
	public OutlookFolder? GetFolderFromId(string entryId, string storeId)
	{
		OutlookFolder? folder = null;

		MAPIFolder? mapiFolder = GetFolderFromIdInternal(entryId, storeId);

		if (mapiFolder != null)
		{
			folder = new(mapiFolder);
		}

		return folder;
	}

	/// <summary>
	/// Gets an item from its entry id.
	/// </summary>
	/// <param name="entryId">The entry id of the item.</param>
	/// <returns>The item if found; otherwise, null.</returns>
	public object? GetItemFromId(string entryId)
	{
		object? item = null;

		if (session != null)
		{
			item = session.GetItemFromID(entryId);
		}

		return item;
	}

	/// <summary>
	/// Opens a PST and attaches it to the current Outlook session.
	/// </summary>
	/// <param name="path">The PST file path, or null.</param>
	/// <param name="createIfMissing">Whether to create the PST file if it does
	/// not exist. An existing PST can be attached in either case.</param>
	/// <returns>The store, or null if the path is null, the session is
	/// unavailable, or the store is not found.</returns>
	public Store? GetStore(string? path, bool createIfMissing = true)
	{
		Store? store = null;

		if (session != null)
		{
			if (path == null)
			{
				Log.Error("GetStore called with null path");
			}
			else
			{
				path = GetAdjustedPstPath(path, createIfMissing);

				bool exists = File.Exists(path);

				if (exists == false && createIfMissing == false)
				{
					Log.Warn("Store file does not exist: " + path);
				}
				else
				{
					if (exists == true)
					{
						session.AddStore(path);
					}
					else if (exists == false && createIfMissing == true)
					{
						Log.Info("Attempting to create store file: " + path);

						// If the .pst file does not exist, Outlook creates it.
						session.AddStore(path);
					}

					store = FindStore(path);
				}
			}
		}

		return store;
	}

	/// <summary>
	/// Opens a mail item file and returns an OutlookMail object.
	/// </summary>
	/// <param name="filePath">The path to the mail item file.</param>
	/// <returns>The wrapped mail item, or null if Outlook is unavailable
	/// or the opened item is not a mail item.</returns>
	/// <remarks>Errors opening the file are propagated to the caller.</remarks>
	public OutlookMail? OpenMailItemFile(string filePath)
	{
		OutlookMail? outlookMailItem = null;
		object? item = OpenSharedItem(filePath);

		if (item is MailItem mailItem)
		{
			outlookMailItem = new(mailItem);
		}
		else if (item is not null)
		{
			Marshal.ReleaseComObject(item);
		}

		return outlookMailItem;
	}

	/// <summary>
	/// Opens a shared item in Outlook.
	/// </summary>
	/// <param name="filePath">The path or URL of the shared item.</param>
	/// <returns>The opened item, or null if Outlook is unavailable.</returns>
	/// <remarks>Errors opening the item are propagated to the caller.</remarks>
	public object? OpenSharedItem(string filePath)
	{
		object? item = null;

		if (session != null)
		{
			// session is Namespace
			item = session.OpenSharedItem(filePath);
		}

		return item;
	}

	/// <summary>
	/// Removes a store from Outlook.
	/// </summary>
	/// <param name="store">The store to remove.</param>
	/// <returns>Returns true if a store was detached; false if no matching
	/// store was attached.</returns>
	public bool RemoveStore(Store? store)
	{
		bool result = false;

		if (store != null)
		{
			string displayName = store.DisplayName;
			Log.Info("Begin to Removing store: " + displayName);

			MAPIFolder rootFolder = store.GetRootFolder();

			try
			{
				if (session != null)
				{
					session.RemoveStore(rootFolder);

					Log.Info("Store removed successfully: " + displayName);
					result = true;
				}
			}
			finally
			{
				Marshal.ReleaseComObject(rootFolder);
			}
		}
		else
		{
			Log.Warn("Store not present");
		}

		return result;
	}

	/// <summary>
	/// Removes a store from Outlook.
	/// </summary>
	/// <param name="path">The PST file path, or null.</param>
	/// <returns>True if a store was detached; false if the path is null or
	/// no matching store was attached.</returns>
	/// <remarks>The actual file will not be deleted.  Even after removing the
	/// store, Outlook may keep the file locked for a short time.</remarks>
	public bool RemoveStore(string? path)
	{
		bool result = false;

		if (path == null)
		{
			Log.Error("RemoveStore called with null path");
		}
		else
		{
			Log.Info("Attempting to remove store: " + path);

			Store? store = FindStore(path);

			if (store != null)
			{
				try
				{
					result = RemoveStore(store);
				}
				finally
				{
					Marshal.ReleaseComObject(store);
				}
			}
		}

		return result;
	}

	/// <summary>
	/// Finds a matching store among those already attached to Outlook.
	/// </summary>
	/// <param name="storePath">The PST path to match.</param>
	/// <returns>The acquired store, or null if no match is found.</returns>
	internal Store? FindStore(string? storePath)
	{
		Store? store = null;

		if (session != null && storePath != null)
		{
			storePath = GetAdjustedPstPath(storePath, false);
			Stores stores = session.Stores;

			try
			{
				int total = stores.Count;

				for (int index = 1; index <= total; index++)
				{
					Store? checkStore = CheckStore(stores, storePath, index);

					if (checkStore != null)
					{
						store = checkStore;
						break;
					}
				}
			}
			finally
			{
				Marshal.ReleaseComObject(stores);
			}

			if (store == null)
			{
				Log.Warn("Store not found: " + storePath);
			}
		}

		return store;
	}

	/// <summary>
	/// Gets a folder from its entry id and store id.
	/// </summary>
	/// <param name="entryId">The entry id of the folder.</param>
	/// <param name="storeId">The store id of the folder.</param>
	/// <returns>The MAPI folder if found; otherwise, null.</returns>
	internal MAPIFolder? GetFolderFromIdInternal(string entryId, string storeId)
	{
		MAPIFolder? mapiFolder = null;

		if (session != null)
		{
			mapiFolder = session.GetFolderFromID(entryId, storeId);
		}

		return mapiFolder;
	}

	/// <summary>
	/// Gets an item from its entry id and store id.
	/// </summary>
	/// <param name="entryId">The entry id of the item.</param>
	/// <param name="storeId">The store id of the item.</param>
	/// <returns>The item if found; otherwise, null.</returns>
	internal object? GetItemFromIdInternal(string entryId, string storeId)
	{
		object? item = null;

		if (session != null)
		{
			item = session.GetItemFromID(entryId, storeId);
		}

		return item;
	}

	private static Store? CheckStore(
		Stores stores, string storePath, int index)
	{
		Store? store = null;
		Store? checkStore = null;

		try
		{
			checkStore = stores[index];
		}
		catch (UnauthorizedAccessException exception)
		{
			Log.Error(exception.ToString());
		}

		if (checkStore == null)
		{
			Log.Warn("Enumerating stores - store is null");
		}
		else
		{
			try
			{
				string filePath = checkStore.FilePath;

				if (!string.IsNullOrWhiteSpace(filePath) &&
					StorePath.AreEqual(filePath, storePath))
				{
					// Transfer this reference to the caller.
					store = checkStore;
					checkStore = null;
				}
			}
			finally
			{
				if (checkStore != null)
				{
					Marshal.ReleaseComObject(checkStore);
				}
			}
		}

		return store;
	}

	private static string GetAdjustedPstPath(string path, bool createIfMissing)
	{
		path = Path.GetFullPath(path);

		string extension = Path.GetExtension(path);

		if (!extension.Equals(
			".pst", StringComparison.OrdinalIgnoreCase))
		{
			string newPath = path + ".pst";

			bool exists = File.Exists(path);
			bool newExists = File.Exists(newPath);

			if (exists == false || newExists == true ||
				createIfMissing == true)
			{
				path = newPath;
			}
		}

		return path;
	}
}
