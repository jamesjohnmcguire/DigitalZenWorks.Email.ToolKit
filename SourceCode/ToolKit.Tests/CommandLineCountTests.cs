/////////////////////////////////////////////////////////////////////////////
// <copyright file="CommandLineCountTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System.Threading.Tasks;
using NUnit.Framework;
using Program = DigitalZenWorks.Email.ToolKit.Application.Program;

/// <summary>
/// Tests CLI parsing of the top senders count without activating Outlook.
/// </summary>
internal sealed class CommandLineCountTests
{
	/// <summary>
	/// Verifies both option forms accept a positive count.
	/// </summary>
	/// <param name="option">The short or long count option.</param>
	/// <param name="value">The requested count.</param>
	/// <returns>A task representing the asynchronous test.</returns>
	[Test]
	public async Task CountAcceptsPositiveValues(
		[Values("--count", "-c")] string option,
		[Values("1", "25", "2147483647")] string value)
	{
		FakeOutlookService outlook = new();
		string[] arguments =
			["list-top-senders", option, value, "archive.pst"];

		int result = await Program.RunAsync(arguments, outlook).
			ConfigureAwait(false);

		Assert.That(outlook.ConnectCallCount, Is.EqualTo(1));
		Assert.That(result, Is.Not.Zero);
		Assert.That(outlook.SessionAccessCount, Is.Zero);
	}

	/// <summary>
	/// Verifies the count value cannot satisfy the required store path.
	/// </summary>
	/// <remarks>
	/// The option was once defined without a value, so the number became the
	/// store path and the count silently became zero.
	/// </remarks>
	/// <param name="option">The short or long count option.</param>
	/// <returns>A task representing the asynchronous test.</returns>
	[TestCase("--count")]
	[TestCase("-c")]
	public async Task CountDoesNotReplaceRequiredParameter(string option)
	{
		FakeOutlookService outlook = new();
		string[] arguments = ["list-top-senders", option, "10"];

		int result = await Program.RunAsync(arguments, outlook).
			ConfigureAwait(false);

		Assert.That(result, Is.Not.Zero);
		Assert.That(outlook.ConnectCallCount, Is.Zero);
		Assert.That(outlook.SessionAccessCount, Is.Zero);
	}

	/// <summary>
	/// Verifies invalid counts fail before contacting Outlook.
	/// </summary>
	/// <param name="option">The short or long count option.</param>
	/// <param name="value">An invalid count.</param>
	/// <returns>A task representing the asynchronous test.</returns>
	[Test]
	public async Task CountRejectsInvalidValues(
		[Values("--count", "-c")] string option,
		[Values("0", "-1", "2147483648", "abc", "1.5", "", " ")]
		string value)
	{
		FakeOutlookService outlook = new();
		string[] arguments =
			["list-top-senders", "archive.pst", option, value];

		int result = await Program.RunAsync(arguments, outlook).
			ConfigureAwait(false);

		Assert.That(result, Is.Not.Zero);
		Assert.That(outlook.ConnectCallCount, Is.Zero);
		Assert.That(outlook.SessionAccessCount, Is.Zero);
	}

	/// <summary>
	/// Verifies an option without its value fails before contacting Outlook.
	/// </summary>
	/// <param name="option">The short or long count option.</param>
	/// <returns>A task representing the asynchronous test.</returns>
	[TestCase("--count")]
	[TestCase("-c")]
	public async Task CountRejectsMissingValue(string option)
	{
		FakeOutlookService outlook = new();
		string[] arguments = ["list-top-senders", "archive.pst", option];

		int result = await Program.RunAsync(arguments, outlook).
			ConfigureAwait(false);

		Assert.That(result, Is.Not.Zero);
		Assert.That(outlook.ConnectCallCount, Is.Zero);
		Assert.That(outlook.SessionAccessCount, Is.Zero);
	}

	/// <summary>
	/// Verifies the count belongs only to the top senders command.
	/// </summary>
	/// <returns>A task representing the asynchronous test.</returns>
	[Test]
	public async Task CountIsNotAcceptedByOtherCommands()
	{
		FakeOutlookService outlook = new();
		string[] arguments = ["list-ids", "archive.pst", "--count", "10"];

		int result = await Program.RunAsync(arguments, outlook).
			ConfigureAwait(false);

		Assert.That(result, Is.Not.Zero);
		Assert.That(outlook.ConnectCallCount, Is.Zero);
	}
}
