/////////////////////////////////////////////////////////////////////////////
// <copyright file="EmlExportCleanupTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System;
using System.IO;
using System.Reflection;
using NUnit.Framework;

/// <summary>
/// Tests EML export cleanup using a real temporary file.
/// </summary>
internal sealed class EmlExportCleanupTests
{
	/// <summary>
	/// Verifies a locked temporary file can be cleaned up after release.
	/// </summary>
	/// <remarks>
	/// Deny delete sharing to reproduce the Outlook lock without Outlook
	/// or a timing-dependent filesystem race.
	/// </remarks>
	[Test]
	public void DeleteTemporaryExportFileToleratesSharingViolation()
	{
		MethodInfo? method = typeof(OutlookMail).GetMethod(
			"DeleteTemporaryExportFile",
			BindingFlags.NonPublic | BindingFlags.Static);
		Assert.That(method, Is.Not.Null);
		Action<string> cleanup = method!.CreateDelegate<Action<string>>();
		string path = Path.GetTempFileName();

		try
		{
			using (FileStream locked = File.Open(
				path, FileMode.Open, FileAccess.Read, FileShare.Read))
			{
				Assert.That(
					() => File.Delete(path),
					Throws.TypeOf<IOException>());
				Assert.DoesNotThrow(() => cleanup(path));
				Assert.That(File.Exists(path), Is.True);
			}

			cleanup(path);

			Assert.That(File.Exists(path), Is.False);
		}
		finally
		{
			File.Delete(path);
		}
	}
}
