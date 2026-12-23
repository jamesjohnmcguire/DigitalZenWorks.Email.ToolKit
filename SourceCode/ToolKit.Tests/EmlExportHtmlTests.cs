/////////////////////////////////////////////////////////////////////////////
// <copyright file="EmlExportHtmlTests.cs" company="James John McGuire">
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

/// <summary>
/// Tests adding Outlook's HTML to exported messages, without Outlook.
/// </summary>
internal sealed class EmlExportHtmlTests
{
	private const string OutlookHtml = "<p>From Outlook</p>";
	private const string Content = "ATTACHMENT-DATA";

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

		using MimeMessage result = RoundTrip(source);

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

	private static MimeMessage RoundTrip(MimeMessage source)
	{
		using MemoryStream eml = new();
		source.WriteTo(eml);
		eml.Position = 0;
		using MemoryStream msg = new();
		EmlConverter.ConvertEmlToMsg(eml, msg);
		msg.Position = 0;
		MemoryStream output = new();
		EmlConverter.ConvertMsgToEml(msg, output, OutlookHtml);
		output.Position = 0;

		return MimeMessage.Load(output);
	}
}
