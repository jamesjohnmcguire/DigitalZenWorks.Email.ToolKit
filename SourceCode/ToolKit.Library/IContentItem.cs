/////////////////////////////////////////////////////////////////////////////
// <copyright file="IContentItem.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

namespace DigitalZenWorks.Email.ToolKit;

using Microsoft.Office.Interop.Outlook;

/// <summary>
/// Content Item Interface.
/// </summary>
public interface IContentItem
{
	/// <summary>
	/// Gets the item's hash text.
	/// </summary>
	/// <value>The item's hash stext.</value>
	/// <remarks>An opaque value for finding duplicates, not a permanent
	/// identifier. It can change between library versions, comparison
	/// options, runtimes, cultures, time zones, and Outlook configurations.
	/// Do not persist it; recalculate before comparing.</remarks>
	string Hash { get; }

	/// <summary>
	/// Gets the item's synopses text.
	/// </summary>
	/// <value>The item's synopses text.</value>
	string Synopses { get; }

	/// <summary>
	/// Deletes the given item.
	/// </summary>
	public void Delete();

	/// <summary>
	/// Moves the given item.
	/// </summary>
	/// <param name="destination">The destination folder.</param>
	public void Move(MAPIFolder destination);
}
