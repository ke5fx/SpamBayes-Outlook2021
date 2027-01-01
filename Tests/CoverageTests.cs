using System;
using System.IO;
using System.Linq;
using SpamBayes;

internal static class CoverageTests
{
    private static string[] Message(string id, string body, bool headers, bool routing = false)
    {
        string sender = id + "@" + id + ".example";
        string block = "From: " + sender + "\r\nTo: Me <me@home.example>\r\nSubject: Notice\r\n" +
            "Received: from mx.sender.test ([192.0.2.7]) by mx.local\r\nDate: Thu, 31 Dec 2026 08:10:05 -0800\r\n" +
            "MIME-Version: 1.0\r\nMessage-ID: <id@" + id + ".example>\r\nContent-Type: text/plain; charset=utf-8";
        return Tokenizer.Extract("Notice", body, sender, "", new string[0], headers ? block : null, routing);
    }

    public static void Run(string root)
    {
        GroupMinimum(false);
        GroupMinimum(true);
        var target = Message("newcontact", "meeting tomorrow", true);
        foreach (var withHeaders in new[] { 0, 1, 12, 25, 50 })
        {
            var model = new Classifier();
            for (int i = 0; i < 50; ++i)
            {
                model.Learn(new Example("s" + i, true, Message("s" + i, "prize lottery cash", withHeaders != 0)));
                model.Learn(new Example("g" + i, false, Message("g" + i, "schedule meeting project", i < withHeaders)));
            }
            double baseline = model.Evaluate(new[] { "meeting" }).Probability;
            for (int i = 0; i <= 2; ++i)
            {
                if (i > 0) model.Learn(new Example("new" + i, true, Message("new" + i, "cash", true)));
                var result = model.Evaluate(target);
                Tests.Check(model.CanFile && result.Probability == baseline && result.Classify(20, 90) == Verdict.Good &&
                            result.Clues.Single().Token == "meeting", "Common headers neutral with " + withHeaders +
                            " refreshed good and " + i + " additional spam");
            }
        }

        // Headers on 20 good and 60 spam messages. Ten good and all 60 spam
        // contain this particular mailer. Other examples have no headers.
        var rates = new Classifier();
        for (int i = 0; i < 100; ++i)
        {
            rates.Learn(new Example("g" + i, false, i >= 20 ? new[] { "meeting" } :
                new[] { "message-id:invalid", i < 10 ? "x-mailer:a" : "x-mailer:b" }));
            rates.Learn(new Example("s" + i, true, i >= 60 ? new[] { "cash" } :
                new[] { "message-id:invalid", "x-mailer:a" }));
        }
        var mailer = rates.Evaluate(new[] { "x-mailer:a" });
        Tests.Check(Math.Abs(mailer.Probability - (0.225 + 70 * (2.0 / 3)) / 70.45) < 1e-12 &&
                    mailer.Clues.Single().Good == 10 && mailer.Clues.Single().Spam == 60,
                    "Header rates use comparable examples and keep real observation counts");

        var modelPath = Path.Combine(root, "coverage.sb");
        var good = new Example("good", false, Message("friend", "meeting", false));
        var spam = new Example("spam", true, Message("offer", "cash <https://sale.test>", true, true));
        var mixed = new[] { "message-id:@offer.example", "received:mx.sender.test", "url:sale" };
        using (var store = new TrainingStore(modelPath))
        {
            store.Train(new[] { good, spam });
            Tests.Check(store.Model.Evaluate(mixed).Clues.Length == 0, "No one-sided header, routing or URL evidence");
            Tests.Check(store.Model.Evaluate(new[] { "from:addr:friend", "from:addr:offer" }).Clues.Length == 2,
                        "Legacy sender clues still use all training");
            store.Train(new[] { new Example("good", false, Message("friend", "meeting", true)) });
            store.Train(Enumerable.Range(1, 19).SelectMany(i => new[] {
                new Example("friend" + i, false, Message("friend" + i, "meeting https://work.test", true, true)),
                new Example("offer" + i, true, Message("offer" + i, "cash https://sale.test", true, true))
            }).ToArray());
            Tests.Check(store.Model.Evaluate(mixed).Clues.Single().Token == mixed[0],
                        "Ordinary header coverage does not imply routing or link coverage");
            store.Train(new[] { new Example("other", false, Message("other", "meeting https://work.test", true, true)) });
            var score = store.Model.Evaluate(new[] { mixed[0], mixed[1], "proto:https", "url:test" });
            Tests.Check(score.Clues.Single().Token == "message-id:@offer.example",
                        "Common routes and links are neutral despite different coverage");
            Tests.Check(store.Model.Evaluate(new[] { "url:sale" }).Probability > 0.8, "Distinctive link can contribute");
            store.Train(new[] { new Example("other", true, spam.Words) });
            Tests.Check(store.Model.Evaluate(mixed).Clues.Single().Token == mixed[0],
                        "Reclassification drops routing and URL coverage below 20 without disabling headers");
            store.Train(new[] { new Example("latest", false, new[] { "meeting" }) });
            store.ApplyLimits(20, 21);
            Tests.Check(store.Model.Evaluate(mixed).Clues.Length == 0 && store.Model.Label("good") == false,
                        "Expired headers no longer count even when the label remains");
            while (store.CompactPending) store.CompactStep();
        }
        using (var store = new TrainingStore(modelPath, false, true, 20, 21))
        {
            Tests.Check(store.Model.Evaluate(mixed).Clues.Length == 0 && store.Model.Spam == 21 &&
                        store.Model.Good == 20 && store.Model.LabelOnly == 1,
                        "Compaction and reload preserve coverage and ignore label-only records");
            store.ApplyLimits(21, 21);
            store.Train(new[] { new Example("good", false, Message("friend", "meeting https://work.test", true, true)) });
            Tests.Check(store.Model.Evaluate(mixed).Clues.Length == 2, "Reactivation restores evidence once");
        }
    }

    private static void GroupMinimum(bool smallClassIsSpam)
    {
        var model = new Classifier();
        for (int i = 0; i < 50; i++)
        {
            model.Learn(new Example("good" + i, false, new[] { "meeting" }));
            model.Learn(new Example("spam" + i, true, new[] { "prize" }));
        }
        string[] clues = { "content-type:text/html", "received:mx.example", "url:example" };
        string[] other = { "content-type:text/plain", "received:other.test", "url:other" };
        for (int i = 0; i < 30; i++)
            model.Learn(new Example("large" + i, !smallClassIsSpam, clues));
        for (int i = 1; i <= 19; i++)
        {
            var example = new Example("small" + i, smallClassIsSpam, other);
            model.Learn(example);
            model.Learn(example);
            Tests.Check(model.CanFile && model.Evaluate(clues).Clues.Length == 0 &&
                        model.Evaluate(new[] { "meeting" }).Probability < .2,
                        "Sparse groups stay inactive even when filing is enabled and training repeats");
        }
        model.Learn(new Example("twentieth", smallClassIsSpam, other.Take(1)));
        Tests.Check(model.Evaluate(clues).Clues.Single().Token == clues[0], "Headers reach 20 first");
        model.Learn(new Example("twentieth", smallClassIsSpam, other.Take(2)));
        Tests.Check(model.Evaluate(clues).Clues.Length == 2, "Routing reaches 20 independently of links");
        model.Learn(new Example("twentieth", smallClassIsSpam, other));
        Tests.Check(model.Evaluate(clues).Clues.Length == 3, "All groups contribute at 20 per class");
        model.Learn(new Example("twentieth", !smallClassIsSpam, other));
        Tests.Check(model.Evaluate(clues).Clues.Length == 0, "A correction immediately disables all three groups");
    }
}
