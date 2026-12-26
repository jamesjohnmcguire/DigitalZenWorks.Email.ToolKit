/////////////////////////////////////////////////////////////////////////////
// <copyright file="EmlExportAddressTests.cs"
// company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System.IO;
using System.Linq;
using System.Text;
using MimeKit;
using NUnit.Framework;
using OpenMcdf;

/// <summary>
/// Verifies how EML export handles Exchange addresses stored in an MSG.
/// </summary>
internal sealed class EmlExportAddressTests
{
	private const string RecipientStorage = "__recip_version1.0_#00000000";
	private const string SmtpAddress = "__substg1.0_39FE001F";
	private const string SenderAddress = "sender@example.com";
	private const string RecipientAddress = "recipient@example.com";

	/// <summary>
	/// Verifies that export keeps a stored SMTP address for an Exchange
	/// sender or recipient.
	/// </summary>
	/// <param name="isSender">Whether to change the sender.</param>
	/// <remarks>
	/// The fixture replaces one SMTP address with a legacy Exchange DN and
	/// stores the SMTP address in the separate property used by Outlook.
	/// </remarks>
	[TestCase(true)]
	[TestCase(false)]
	public void ConvertMsgToEmlKeepsStoredSmtpAddress(bool isSender)
	{
		using MemoryStream msg = CreateMessage();
		using (RootStorage root =
			RootStorage.Open(msg, StorageModeFlags.LeaveOpen))
		{
			SetExchangeAddress(root, isSender);
			if (isSender == true)
			{
				WriteString(root, "__substg1.0_5D01001F", SenderAddress);
			}
			else
			{
				Storage recipient = root.OpenStorage(RecipientStorage);
				WriteString(recipient, SmtpAddress, RecipientAddress);
			}
		}

		msg.Position = 0;
		byte[] original = msg.ToArray();
		using MemoryStream output = new();

		EmlConverter.ConvertMsgToEml(msg, output, null);

		output.Position = 0;
		using MimeMessage exported = MimeMessage.Load(output);
		Assert.That(
			exported.From.Mailboxes.Select(mailbox => mailbox.Address),
			Is.EqualTo(new[] { SenderAddress }));
		Assert.That(
			exported.To.Mailboxes.Select(mailbox => mailbox.Address),
			Is.EqualTo(new[] { RecipientAddress }));
		Assert.That(exported.Subject, Is.EqualTo("Exchange address fixture"));
		Assert.That(msg.ToArray(), Is.EqualTo(original));
	}

	/// <summary>
	/// Verifies a missing SMTP address prevents writing an incomplete EML.
	/// </summary>
	/// <param name="isSender">Whether to change the sender.</param>
	/// <param name="hasUnusableSmtp">Whether to store an invalid address.</param>
	[TestCase(true, false)]
	[TestCase(false, false)]
	[TestCase(false, true)]
	public void ConvertMsgToEmlRejectsUnresolvedExchangeAddress(
		bool isSender, bool hasUnusableSmtp)
	{
		using MemoryStream msg = CreateMessage();
		using (RootStorage root =
			RootStorage.Open(msg, StorageModeFlags.LeaveOpen))
		{
			SetExchangeAddress(root, isSender);
			if (hasUnusableSmtp == true)
			{
				Storage recipient = root.OpenStorage(RecipientStorage);
				WriteString(recipient, SmtpAddress, "local-name");
			}
		}

		msg.Position = 0;
		using MemoryStream output = new();
		string role = "recipient";
		if (isSender == true)
		{
			role = "sender";
		}

		Assert.That(
			() => EmlConverter.ConvertMsgToEml(msg, output, null),
			Throws.TypeOf<System.NotSupportedException>().
				With.Message.Contains("Exchange " + role));
		Assert.That(output.Length, Is.Zero);
	}

	private static MemoryStream CreateMessage()
	{
		using MimeMessage source = new();
		source.From.Add(new MailboxAddress("Sender", SenderAddress));
		source.To.Add(new MailboxAddress("Recipient", RecipientAddress));
		source.Subject = "Exchange address fixture";
		source.Body = new TextPart("plain") { Text = "Message body" };
		using MemoryStream eml = new();
		source.WriteTo(eml);
		eml.Position = 0;

		MemoryStream msg = new();
		EmlConverter.ConvertEmlToMsg(eml, msg);
		msg.Position = 0;

		return msg;
	}

	private static void RemoveStream(Storage storage, string name)
	{
		if (storage.EnumerateEntries().Any(entry => entry.Name == name))
		{
			storage.Delete(name);
		}
	}

	private static void SetExchangeAddress(RootStorage root, bool isSender)
	{
		const string exchangeDn = "/O=Example/OU=Exchange/CN=Mailbox";
		if (isSender == true)
		{
			RemoveStream(root, SmtpAddress);
			RemoveStream(root, "__substg1.0_5D01001F");
			WriteString(root, "__substg1.0_0C1E001F", "EX");
			WriteString(root, "__substg1.0_0C1F001F", exchangeDn);
		}
		else
		{
			Storage recipient = root.OpenStorage(RecipientStorage);
			RemoveStream(recipient, SmtpAddress);
			WriteString(recipient, "__substg1.0_3002001F", "EX");
			WriteString(recipient, "__substg1.0_3003001F", exchangeDn);
		}
	}

	private static void WriteString(Storage storage, string name, string value)
	{
		RemoveStream(storage, name);
		byte[] bytes = Encoding.Unicode.GetBytes(value);
		using CfbStream stream = storage.CreateStream(name);
		stream.Write(bytes, 0, bytes.Length);
	}
}
