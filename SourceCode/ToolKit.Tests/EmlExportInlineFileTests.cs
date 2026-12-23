/////////////////////////////////////////////////////////////////////////////
// <copyright file="EmlExportInlineFileTests.cs"
// company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System.IO;
using System.Linq;
using MimeKit;
using NUnit.Framework;

/// <summary>
/// Tests that files with content IDs survive export when the MSG has no
/// stored HTML, without Outlook.
/// </summary>
internal sealed class EmlExportInlineFileTests
{
	private const string ContentId = "pic@example.com";
	private const string Html = "<p><img src=\"cid:pic@example.com\"></p>";

	/// <summary>
	/// Verifies files with content IDs keep their bytes, names, and IDs.
	/// </summary>
	/// <param name="hasText">Whether the message has a text body.</param>
	/// <param name="outlookHtml">The HTML supplied by Outlook.</param>
	[Test]
	public void ConvertMsgToEmlKeepsFilesWithContentIds(
		[Values] bool hasText,
		[Values(Html, "<p>No references</p>", null)] string? outlookHtml)
	{
		byte[] picture = [137, 80, 78, 71, 13, 10, 26, 10];
		byte[] notes = "line one\nline two\n"u8.ToArray();
		using MimeMessage source = new();
		source.From.Add(new MailboxAddress("Sender", "sender@example.com"));
		source.To.Add(new MailboxAddress("To", "to@example.com"));
		source.Subject = "Inline files";
		using TextPart text = new("plain") { Text = "Plain" };
		Multipart body = new("mixed")
		{
			CreatePart("image", "png", "pic.png", picture, ContentId),
			CreatePart("text", "plain", "notes.txt", notes, "notes@x.test"),
			CreatePart("application", "pdf", "loose.pdf", [1, 2, 3], null)
		};

		if (hasText == true)
		{
			body.Insert(0, text);
		}

		source.Body = body;
		using MemoryStream eml = new();
		source.WriteTo(eml);
		eml.Position = 0;
		using MemoryStream msg = new();
		EmlConverter.ConvertEmlToMsg(eml, msg);
		msg.Position = 0;
		byte[] original = msg.ToArray();
		using MemoryStream output = new();

		EmlConverter.ConvertMsgToEml(msg, output, outlookHtml);

		output.Position = 0;
		using MimeMessage result = MimeMessage.Load(output);
		MimePart[] files = result.BodyParts.OfType<MimePart>().
			Where(part => part.FileName != null).ToArray();
		string[] names = ["pic.png", "notes.txt", "loose.pdf"];
		Assert.That(
			files.Select(part => part.FileName), Is.EquivalentTo(names));
		MimePart image = files.Single(part => part.FileName == "pic.png");
		Assert.That(image.ContentId, Is.EqualTo(ContentId));
		using MemoryStream decoded = new();
		image.Content!.DecodeTo(decoded);
		Assert.That(decoded.ToArray(), Is.EqualTo(picture));
		Assert.That(
			files.Single(part => part.FileName == "notes.txt").ContentId,
			Is.EqualTo("notes@x.test"));
		Assert.That(result.HtmlBody?.Trim(), Is.EqualTo(outlookHtml));
		bool related = Find(result.Body!).OfType<MultipartRelated>().Any();
		Assert.That(related, Is.EqualTo(outlookHtml == Html));
		Assert.That(msg.ToArray(), Is.EqualTo(original));
	}

	private static MimePart CreatePart(
		string mediaType,
		string subtype,
		string fileName,
		byte[] data,
		string? contentId)
	{
		MimePart part = new(mediaType, subtype)
		{
			Content = new MimeContent(new MemoryStream(data)),
			ContentDisposition =
				new ContentDisposition(ContentDisposition.Attachment),
			ContentTransferEncoding = ContentEncoding.Base64,
			FileName = fileName
		};

		if (contentId != null)
		{
			part.ContentId = contentId;
		}

		return part;
	}

	private static System.Collections.Generic.IEnumerable<MimeEntity> Find(
		MimeEntity entity)
	{
		yield return entity;

		if (entity is Multipart multipart)
		{
			foreach (MimeEntity child in multipart.SelectMany(Find))
			{
				yield return child;
			}
		}
	}
}
