/////////////////////////////////////////////////////////////////////////////
// <copyright file="EmlExportHtmlTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System;
using System.IO;
using System.Linq;
using System.Text;
using MimeKit;
using NUnit.Framework;
using OpenMcdf;

/// <summary>
/// Tests adding Outlook's HTML to exported messages, without Outlook.
/// </summary>
internal sealed class EmlExportHtmlTests
{
	private const string OutlookHtml = "<p>From Outlook</p>";
	private const string Content = "ATTACHMENT-DATA";
	private const uint CodePageTag = 0x3FDE0003;
	private const string HtmlName = "__substg1.0_10130102";
	private const string PropertiesName = "__properties_version1.0";

	/// <summary>
	/// Verifies a lone attachment stays an attachment beside the HTML body.
	/// </summary>
	/// <param name="mediaType">The MIME media type of the attachment.</param>
	/// <param name="subtype">The MIME subtype of the attachment.</param>
	/// <param name="fileName">The attachment file name.</param>
	[TestCase("application", "octet-stream", "data.bin")]
	[TestCase("text", "plain", "notes.txt")]
	[TestCase("text", "html", "page.html")]
	public void ConvertMsgToEmlKeepsHtmlWithSoleAttachment(
		string mediaType, string subtype, string fileName)
	{
		using MimeMessage source = new();
		source.From.Add(new MailboxAddress("Sender", "sender@example.com"));
		source.To.Add(new MailboxAddress("To", "to@example.com"));
		source.Subject = "Sole attachment";
		MimePart attachment = new(mediaType, subtype)
		{
			Content = new MimeContent(
				new MemoryStream(Encoding.ASCII.GetBytes(Content))),
			ContentDisposition =
				new ContentDisposition(ContentDisposition.Attachment),
			ContentTransferEncoding = ContentEncoding.Base64,
			FileName = fileName
		};
		source.Body = attachment;
		using MemoryStream msg = ConvertToMsg(source);

		using MimeMessage result = ConvertToEml(msg, OutlookHtml);

		Assert.That(result.HtmlBody?.Trim(), Is.EqualTo(OutlookHtml));
		MimePart[] attachments =
			result.Attachments.OfType<MimePart>().ToArray();
		Assert.That(attachments, Has.Length.EqualTo(1));
		Assert.That(attachments[0].FileName, Is.EqualTo(fileName));
		using MemoryStream decoded = new();
		attachments[0].Content!.DecodeTo(decoded);
		Assert.That(
			Encoding.ASCII.GetString(decoded.ToArray()).TrimEnd(),
			Is.EqualTo(Content));
	}

	/// <summary>
	/// Verifies stored HTML is decoded with the message's code page.
	/// </summary>
	/// <param name="codePage">The code page of the stored HTML.</param>
	/// <param name="text">Text representable in that code page.</param>
	[TestCase(1252, "caf\u00e9 \u20ac")]
	[TestCase(932, "\u65e5\u672c")]
	[TestCase(50220, "\u65e5\u672c")]
	[TestCase(65001, "caf\u00e9 \u65e5")]
	public void ConvertMsgToEmlDecodesHtmlByCodePage(
		int codePage, string text)
	{
		string html = "<p>" + text + "</p>";
		using MimeMessage source = CreateHtmlMessage();
		using MemoryStream msg = ConvertToMsg(source);
		SetStoredHtml(msg, html, codePage);

		foreach (string? outlookHtml in new[] { OutlookHtml, null })
		{
			using MimeMessage result = ConvertToEml(msg, outlookHtml);

			Assert.That(result.HtmlBody?.Trim(), Is.EqualTo(html));
			Assert.That(result.TextBody?.Trim(), Is.EqualTo("Plain"));
		}
	}

	private static MimeMessage CreateHtmlMessage()
	{
		MimeMessage source = new();
		source.From.Add(new MailboxAddress("Sender", "sender@example.com"));
		source.To.Add(new MailboxAddress("To", "to@example.com"));
		source.Subject = "Code page";
		source.Body = new MultipartAlternative
		{
			new TextPart("plain") { Text = "Plain" },
			new TextPart("html") { Text = "<p>Placeholder</p>" }
		};

		return source;
	}

	private static MemoryStream ConvertToMsg(MimeMessage source)
	{
		using MemoryStream eml = new();
		source.WriteTo(eml);
		eml.Position = 0;
		MemoryStream msg = new();
		EmlConverter.ConvertEmlToMsg(eml, msg);
		msg.Position = 0;

		return msg;
	}

	private static MimeMessage ConvertToEml(
		MemoryStream msg, string? outlookHtml)
	{
		msg.Position = 0;
		MemoryStream output = new();
		EmlConverter.ConvertMsgToEml(msg, output, outlookHtml);
		output.Position = 0;

		return MimeMessage.Load(output);
	}

	// Stores the HTML in the given code page, as Outlook does for PR_HTML.
	private static void SetStoredHtml(
		MemoryStream msg, string html, int codePage)
	{
		Encoding encoding =
			CodePagesEncodingProvider.Instance.GetEncoding(codePage) ??
			Encoding.GetEncoding(codePage);
		msg.Position = 0;
		using RootStorage root =
			RootStorage.Open(msg, StorageModeFlags.LeaveOpen);

		byte[] properties;

		using (CfbStream stream = root.OpenStream(PropertiesName))
		{
			properties = new byte[stream.Length];
			stream.ReadExactly(properties);
		}

		// Entries of 16 bytes follow the 32 byte top-level header.
		int offset = 32;

		while (offset < properties.Length &&
			BitConverter.ToUInt32(properties, offset) != CodePageTag)
		{
			offset += 16;
		}

		if (offset == properties.Length)
		{
			Array.Resize(ref properties, offset + 16);
			BitConverter.GetBytes(CodePageTag).CopyTo(properties, offset);
		}

		BitConverter.GetBytes(codePage).CopyTo(properties, offset + 8);
		Replace(root, PropertiesName, properties);
		Replace(root, HtmlName, encoding.GetBytes(html));
	}

	private static void Replace(Storage storage, string name, byte[] data)
	{
		if (storage.TryOpenStream(name, out CfbStream? existing) == true)
		{
			existing.Dispose();
			storage.Delete(name);
		}

		using CfbStream stream = storage.CreateStream(name);
		stream.Write(data, 0, data.Length);
	}
}
