using System;
using System.Linq;
using SpamBayes;

internal static class HeaderTests
{
    public static void Run()
    {
        const string headers =
            "Received: from MAIL.Service.Example (may be forged)\r\n\t([192.0.2.5]) by mx.local\r\n" +
            "Received: from other.example by mail.service.example\r\n" +
            "From: =?UTF-8?Q?Jos=C3=A9_Martin?= <Jose@Example.ORG>\r\n" +
            "Sender: =?utf-8?B?QWxpY2U=?= <relay@Mail.Example.org>\r\n" +
            "Reply-To: \"Doe, Jo\" <Reply@Example.org>\r\n" +
            "To: group: One@example.net,\r\n   Two@example.net;\r\n" +
            "to: Three@example.net\r\n" +
            "Cc: Jane <jane@example.net>\r\n" +
            "X-Mailer: Some   Mailer\r\n\tVersion 1\r\n" +
            "Message-ID: <unique-string@Sender.Example>\r\n" +
            "SUBJECT: =?ISO-8859-1?Q?Caf=E9?=\r\n" +
            "MIME-Version: 1.0\r\n" +
            "Content-Type: Multipart/Related; type=\"text/HTML\";\r\n charset=\"UTF-8\"; boundary=secret-boundary\r\n" +
            "Content-Disposition: Inline\r\n" +
            "X-Spam-Status: bogus-classification\r\nReturn-Path: <private-return@example.com>\r\n" +
            "\r\nReply-To: hidden@body.invalid\r\n";
        var tokens = Tokenizer.Extract("Caf\u00e9", "normal text", "fallback@other.com", "Fallback",
                                       new[] { "test.doc" }, headers);
        foreach (var token in new[] {
            "from:name:jos\u00e9 martin", "from:addr:jose", "from:addr:example.org", "from:charset:utf-8",
            "sender:name:alice", "sender:charset:utf-8", "sender:addr:mail.example.org",
            "reply-to:name:doe, jo", "reply-to:addr:reply", "to:addr:one", "to:addr:two", "to:addr:three",
            "to:no real name:2**2", "to:2**2", "cc:2**0", "cc:name:jane", "cc:addr:example.net",
            "subjectcharset:iso-8859-1", "subject:Caf\u00e9", "x-mailer:some mailer version 1",
            "message-id:@Sender.Example", "header:Received:2", "header:To:1", "header:to:1", "header:SUBJECT:1",
            "header:Return-Path:1", "content-type:multipart/related", "content-type/type:text/html",
            "charset:utf-8", "content-disposition:inline", "normal", "attachment:.doc" })
            Tests.Check(tokens.Contains(token), "Missing header or text feature " + token);
        foreach (var ignored in new[] { "unique-string", "bogus-classification", "secret-boundary",
                                         "private-return", "body.invalid", "fallback", "X-Spam-Status", "received:" })
            Tests.Check(!tokens.Any(t => t.Contains(ignored)), "Unexpected header data " + ignored);

        var route = HeaderTokenizer.Extract(headers, true);
        foreach (var token in new[] { "received:example", "received:service.example", "received:mail.service.example",
                                       "received:192", "received:192.0", "received:192.0.2", "received:192.0.2.5",
                                       "received:(may be forged)" })
            Tests.Check(route.Contains(token), "Missing optional route " + token);
        Tests.Check(!route.Contains("received:mx.local"), "Routing extracts the sending host");
        var file = HeaderTokenizer.Extract("Content-Type: application/octet-stream; name=elsewhere\n" +
            "Content-Disposition: attachment; filename=\"Invoice.PDF.exe\"", false);
        Tests.Check(file.Contains("filename:fname:Invoice.PDF.exe") && file.Contains("filename:fname piece:exe") &&
                    !file.Any(t => t.Contains("elsewhere")), "Disposition filename takes precedence over MIME name");
        Tests.Check(HeaderTokenizer.Extract("Content-Type: text/plain; name=file.txt", false)
            .Contains("filename:fname:file.txt"), "Top-level MIME filename fallback");
        foreach (var boundary in new[] { "Apple-Mail=_12345", "----=_Part_123_456.789", "\"Apple-Mail=_12345\"" })
        {
            string mime = "Content-Type: MULTIPART/related; name=\"Order; Confirmed.txt\";\r\n" +
                "  boundary=" + boundary + "; type=\"text/html\"; CHARSET=UTF-8";
            var related = HeaderTokenizer.Extract(mime, false);
            Tests.Check(related.Contains("content-type:multipart/related") && related.Contains("charset:utf-8") &&
                        related.Contains("content-type/type:text/html") && related.Contains("filename:fname:Order; Confirmed.txt") &&
                        !related.Any(t => t.Contains("12345") || t.EndsWith("text/plain")),
                        "Multipart media type and parameters survive " + boundary);
        }
        Tests.Check(HeaderTokenizer.Extract("Content-Type: nonsense; boundary=bad=bad", false)
            .Contains("content-type:text/plain"), "Invalid media types keep the plain-text fallback");
        Tests.Check(file.Contains("content-disposition:attachment; filename=\"invoice.pdf.exe\""),
                    "Keep original SpamBayes disposition behavior");
        var minimal = HeaderTokenizer.Extract("From: user@host.test\nMessage-ID: broken", false);
        foreach (var token in new[] { "from:no real name:2**0", "to:none", "cc:none", "reply-to:none", "sender:none",
                                       "message-id:invalid", "x-mailer:none", "content-type:text/plain" })
            Tests.Check(minimal.Contains(token), "Missing sparse-header feature " + token);
        var missing = Tokenizer.Extract("hello", "body", "user@example.net", "Pat", new string[0]);
        foreach (string absent in new[] { null, "", "garbage\n  ignored", "\r\nTo: not-a-header",
                                          "From: " + new string('x', 128 * 1024) })
            Tests.Check(Tokenizer.Extract("hello", "body", "user@example.net", "Pat", new string[0], absent)
                        .SequenceEqual(missing), "Absent or unusable headers preserve existing Outlook features");

        var damaged = Tokenizer.Extract("hello", "body", "user@example.net", "Pat", new string[0],
            "From: <>\nContent-Type: nonsense\nTo: malformed, valid@example.net\n" +
            "Cc: =?unknown?B?QQ==?= <copy@domain.test>\nReply-To: =?UTF-8?Q?=ZZ?= <ok@other.test>");
        Tests.Check(damaged.Contains("from:addr:user") && damaged.Contains("to:addr:valid") &&
                    damaged.Contains("body") && damaged.Contains("cc:addr:copy") &&
                    damaged.Contains("reply-to:addr:ok"), "Malformed fields cannot discard valid features");
        string many = "To: " + string.Join(", ", Enumerable.Range(1, 2000).Select(i => "user" + i + "@example.net"));
        var bounded = Tokenizer.Extract("Important", "important", "", "", new string[0], many);
        Tests.Check(bounded.Length <= 514 && bounded.Contains("important") && bounded.Contains("subject:Important"),
                    "Recipient lists leave room for body and subject");
        Tests.Check(Tokenizer.Extract("", string.Join(" ", Enumerable.Range(10000, 8000)), "", "", new string[0],
            headers).Length == Tokenizer.MaxTokens, "Shared limit applies to header and content features together");

        var links = Tokenizer.Extract("", "Click <HTTPS://pay.example.com/login?id=5> or visit www.example.net today. " +
            "href=\"http://first.org/a+b,@user:888/$test;v=ok&next=last#section\" 'FTP://files.test/readme.?!/' " +
            "Afterward", "", "", new string[0]);
        foreach (string token in new[] { "proto:https", "url:pay", "url:example", "url:com", "url:login", "url:id",
            "url:5", "proto:http", "url:first", "url:a", "url:b", "url:user", "url:888", "url:test", "url:v",
            "url:ok", "url:next", "url:last#section", "proto:ftp", "url:files", "url:readme", "click", "afterward" })
            Tests.Check(links.Contains(token), "URL recognition and surrounding text " + token);
        Tests.Check(!links.Contains("url:www") && !links.Contains("url:section") &&
                    !links.Any(t => t.StartsWith("skip:<")), "Only explicit protocols and no duplicate long-word clue");
        var longLink = Tokenizer.Extract("", "<https://host/" + new string('a', 5000) + "/outside> okword " +
            new string(' ', 262144) + "ftp://ignored.example", "", "", new string[0]);
        Tests.Check(longLink.Contains("url:host") && longLink.Contains("okword") && !longLink.Contains("url:outside") &&
                    !longLink.Contains("proto:ftp") && longLink.All(t => t.Length <= 68), "URL and body limits");
    }
}
