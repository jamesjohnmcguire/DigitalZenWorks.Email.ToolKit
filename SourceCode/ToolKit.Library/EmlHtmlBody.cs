/////////////////////////////////////////////////////////////////////////////
// <copyright file="EmlHtmlBody.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit;

using System.Linq;
using System.Text;
using MimeKit;

/// <summary>
/// Repairs the HTML body of a message converted from MSG.
/// </summary>
internal static class EmlHtmlBody
{
	/// <summary>
	/// Corrects decoded HTML or supplies a missing HTML body.
	/// </summary>
	/// <param name="message">The converted message.</param>
	/// <param name="storedHtml">HTML decoded from the original MSG.</param>
	/// <param name="fallbackHtml">HTML supplied by the caller.</param>
	/// <returns>True when the MIME body was changed.</returns>
	/// <remarks>
	/// <para>
	/// MsgKit decodes stored HTML as UTF-8. When the MSG specifies another
	/// code page, <see cref="MsgHtmlReader"/> decodes the original HTML and
	/// this method uses it to correct the converted HTML body.
	/// </para>
	/// <para>
	/// Outlook can recover HTML from compressed RTF when the MSG lacks a
	/// stored HTML body. If MsgKit produces no HTML body, this method
	/// inserts the decoded MSG HTML when available or uses the supplied
	/// fallback. It preserves the plain-text body and attachments.
	/// </para>
	/// <para>
	/// The return value tells the converter whether this step changed the
	/// MIME body. If neither this step nor inline attachment restoration
	/// changes the message, the converter reuses MsgKit's original bytes.
	/// </para>
	/// </remarks>
	internal static bool Repair(
		MimeMessage message, string? storedHtml, string? fallbackHtml)
	{
		bool changed = false;

		if (storedHtml != null)
		{
			// Correct the HTML text that MsgKit decoded as UTF-8.
			changed = ReplaceHtmlBody(message, storedHtml);
		}

		if (changed == false &&
			string.IsNullOrEmpty(message.HtmlBody) == true)
		{
			// Prefer decoded MSG HTML when adding a missing body part.
			string? html = storedHtml ?? fallbackHtml;

			if (string.IsNullOrEmpty(html) == false)
			{
				AddHtmlBody(message, html!);
				changed = true;
			}
		}

		return changed;
	}

	private static void AddHtmlBody(MimeMessage message, string html)
	{
		TextPart? htmlPart = null;

		try
		{
			htmlPart = new TextPart("html");
			htmlPart.Text = html;

			if (message.Body is Multipart mixed &&
				mixed.ContentType.IsMimeType("multipart", "mixed") == true)
			{
				// Keep attachments in the outer MIME container.
				if (mixed.Count > 0 && mixed[0] is TextPart mixedText &&
					mixedText.IsPlain == true &&
					mixedText.IsAttachment == false)
				{
					mixed[0] = new MultipartAlternative { mixedText, htmlPart };
				}
				else
				{
					mixed.Insert(0, htmlPart);
				}

				htmlPart = null;
			}
			else if (message.Body is TextPart text &&
				text.IsPlain == true &&
				text.IsAttachment == false)
			{
				message.Body = new MultipartAlternative { text, htmlPart };
				htmlPart = null;
			}
			else if (message.Body == null)
			{
				message.Body = htmlPart;
				htmlPart = null;
			}
			else
			{
				// A lone attachment or other part stays beside the new body.
				message.Body =
					new Multipart("mixed") { htmlPart, message.Body };
				htmlPart = null;
			}
		}
		finally
		{
			// The MIME message owns the part once it is added to the tree.
			htmlPart?.Dispose();
		}
	}

	private static bool ReplaceHtmlBody(MimeMessage message, string html)
	{
		TextPart? htmlPart = message.BodyParts.OfType<TextPart>().
			FirstOrDefault(part =>
				part.IsHtml == true && part.IsAttachment == false);

		if (htmlPart != null)
		{
			htmlPart.SetText(Encoding.UTF8, html);
			htmlPart.ContentTransferEncoding = ContentEncoding.QuotedPrintable;
		}

		return htmlPart != null;
	}
}
