/////////////////////////////////////////////////////////////////////////////
// <copyright file="CommandLineDeleteTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using NUnit.Framework;
using Program = DigitalZenWorks.Email.ToolKit.Application.Program;

/// <summary>
/// Tests CLI parsing of the delete command without activating Outlook.
/// </summary>
internal sealed class CommandLineDeleteTests
{
	private DirectoryInfo directory = null!;
	private string storePath = null!;

	/// <summary>
	/// Verifies both option forms reach the Outlook connection.
	/// </summary>
	/// <param name="option">The short or long entry ID option.</param>
	/// <returns>A task representing the asynchronous test.</returns>
	[TestCase("--entry-id")]
	[TestCase("-i")]
	public async Task DeleteAcceptsEntryId(string option)
	{
		FakeOutlookService outlook = new();
		string[] arguments = ["delete", storePath, option, "0000"];

		int result = await Program.RunAsync(arguments, outlook).
			ConfigureAwait(false);

		Assert.That(outlook.ConnectCallCount, Is.EqualTo(1));
		Assert.That(result, Is.Not.Zero);
		Assert.That(outlook.SessionAccessCount, Is.Zero);
	}

	/// <summary>
	/// Verifies a missing or blank entry ID fails before contacting Outlook.
	/// </summary>
	/// <param name="extra">The arguments following the store path.</param>
	/// <returns>A task representing the asynchronous test.</returns>
	[TestCaseSource(nameof(InvalidArguments))]
	public async Task DeleteRejectsInvalidArguments(string[] extra)
	{
		FakeOutlookService outlook = new();
		string[] arguments = ["delete", storePath, .. extra];

		int result = await Program.RunAsync(arguments, outlook).
			ConfigureAwait(false);

		Assert.That(result, Is.Not.Zero);
		Assert.That(outlook.ConnectCallCount, Is.Zero);
	}

	/// <summary>
	/// Verifies a missing PST or other file type fails before contacting
	/// Outlook.
	/// </summary>
	/// <param name="fileName">The store file name.</param>
	/// <returns>A task representing the asynchronous test.</returns>
	[TestCase("missing.pst")]
	[TestCase("other.txt")]
	public async Task DeleteRejectsInvalidStore(string fileName)
	{
		string path = Path.Combine(directory.FullName, fileName);

		if (fileName == "other.txt")
		{
			await File.WriteAllTextAsync(path, string.Empty).
				ConfigureAwait(false);
		}

		FakeOutlookService outlook = new();
		string[] arguments = ["delete", path, "--entry-id", "0000"];

		int result = await Program.RunAsync(arguments, outlook).
			ConfigureAwait(false);

		Assert.That(result, Is.Not.Zero);
		Assert.That(outlook.ConnectCallCount, Is.Zero);
	}

	/// <summary>
	/// Creates a placeholder store file.
	/// </summary>
	[SetUp]
	public void SetUp()
	{
		directory = Directory.CreateTempSubdirectory("Email.ToolKit.Delete.");
		storePath = Path.Combine(directory.FullName, "archive.pst");
		File.WriteAllText(storePath, string.Empty);
	}

	/// <summary>
	/// Removes the placeholder files.
	/// </summary>
	[TearDown]
	public void TearDown()
	{
		directory.Delete(true);
	}

	private static IEnumerable<TestCaseData> InvalidArguments()
	{
		yield return Case("NoEntryId");
		yield return Case("NoValue", "--entry-id");
		yield return Case("BlankValue", "--entry-id", " ");
		yield return Case("IdWithoutOption", "0000");
		yield return Case(
			"ExtraArgument", "0000", "--entry-id", "0000");
	}

	private static TestCaseData Case(string name, params string[] extra)
	{
		return new TestCaseData([extra]).SetArgDisplayNames(name);
	}
}
