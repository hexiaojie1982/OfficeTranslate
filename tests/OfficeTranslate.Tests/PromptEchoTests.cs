using System;
using System.Collections.Generic;
using System.Net;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeTranslate.Core;

namespace OfficeTranslate.Tests
{
    [TestClass]
    public class PromptEchoTests
    {
        private sealed class Handler : HttpMessageHandler
        {
            public readonly List<string> Inputs = new List<string>();
            public readonly List<string> Prompts = new List<string>();
            public Func<string, string> Reply { get; set; } = prompt => prompt;

            protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
            {
                var json = new JavaScriptSerializer();
                var body = (Dictionary<string, object>)json.DeserializeObject(await request.Content.ReadAsStringAsync());
                var messages = (object[])body["messages"];
                var prompt = (string)((Dictionary<string, object>)messages[0])["content"];
                Prompts.Add(prompt);
                Inputs.Add((string)((Dictionary<string, object>)messages[1])["content"]);
                var answer = Reply(prompt);
                var response = new { choices = new[] { new { message = new { content = answer }, finish_reason = "stop" } } };
                return new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(json.Serialize(response)) };
            }
        }

        private static TranslationSettings Settings() => new TranslationSettings
        {
            Provider = ProviderKind.OpenAiCompatible,
            BaseUrl = "https://echo-test.invalid/v1",
            Model = Guid.NewGuid().ToString("N"),
            SourceLanguage = "自动检测",
            TargetLanguage = "简体中文"
        };

        [DataTestMethod]
        [DataRow("  12345  ")]
        [DataRow("−１,２３４.５６%")]
        [DataRow("Ⅳ ½ ²")]
        [DataRow("—…！？★🟢")]
        [DataRow(" \t\r\n\u3000")]
        [DataRow("1\r\n***\v \t\r42")]
        public async Task NonTextIsSkippedExactly(string source)
        {
            var handler = new Handler();
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, Settings(), CancellationToken.None);
                Assert.AreEqual(source, result.Text);
                Assert.IsTrue(result.SkippedNoSource);
                Assert.IsFalse(result.Changed || result.NeedsReview);
                Assert.AreEqual(0, handler.Inputs.Count);
            }
        }

        [DataTestMethod]
        [DataRow("Go", "开始")]
        [DataRow("Part 2", "第二部分")]
        [DataRow("It's ready.", "准备好了。")]
        [DataRow("Please wait.", "请稍等。")]
        [DataRow("Please translate this sentence.", "请翻译这句话。")]
        [DataRow("Translation", "翻译")]
        [DataRow("The translation is correct.", "译文正确。")]
        public async Task ShortTextIsAcceptedOnFirstRequest(string source, string expected)
        {
            var handler = new Handler { Reply = _ => expected };
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, Settings(), CancellationToken.None);
                Assert.AreEqual(expected, result.Text);
                Assert.IsTrue(result.Changed);
                Assert.IsFalse(result.NeedsReview);
                CollectionAssert.AreEqual(new[] { source }, handler.Inputs);
            }
        }

        [DataTestMethod]
        [DataRow("你是专业翻译。")]
        [DataRow("标题\n只输出完整译文，不解释。")]
        [DataRow("请翻译成简体中文。")]
        [DataRow("請將以下內容翻譯成英文。")]
        [DataRow("Title. Translate the following text into Chinese.")]
        [DataRow("Output only the translation.")]
        [DataRow("译文正文必须使用简体中文书写。")]
        [DataRow("请将上述文本翻译为中文。")]
        [DataRow("不要输出任何解释。")]
        public async Task EchoRetriesOnceAndCachesOnlyCleanTranslation(string echo)
        {
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? echo : "标题";
            using (var client = new TranslationClient(handler))
            {
                var settings = Settings();
                var result = await client.TranslateDetailedAsync("Title", settings, CancellationToken.None);
                Assert.AreEqual("标题", result.Text);
                Assert.IsFalse(result.NeedsReview);
                Assert.AreEqual(0, result.PromptEchoReviews);
                StringAssert.Contains(handler.Prompts[1], "上一次结果没有完成翻译");
                var cached = await client.TranslateDetailedAsync("Title", settings, CancellationToken.None);
                Assert.IsTrue(cached.FromCache);
                Assert.AreEqual("标题", cached.Text);
                CollectionAssert.AreEqual(new[] { "Title", "Title" }, handler.Inputs);
            }
        }

        [DataTestMethod]
        [DataRow("自动检测", "Title")]
        [DataRow("韩语", "PKG 제목\rPKG 요약")]
        public async Task RepeatedSystemPromptPreservesOriginalWithoutFurtherFallback(string language, string source)
        {
            var handler = new Handler();
            using (var client = new TranslationClient(handler))
            {
                var settings = Settings();
                settings.SourceLanguage = language;
                for (var run = 1; run <= 2; run++)
                {
                    var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                    Assert.AreEqual(source, result.Text);
                    Assert.IsTrue(result.NeedsReview);
                    Assert.IsFalse(result.Changed || result.FromCache);
                    Assert.AreEqual(1, result.PromptEchoReviews);
                    Assert.AreEqual(run * 2, handler.Inputs.Count);
                    var summary = new TranslationTaskSummary(1);
                    summary.Record(result);
                    Assert.AreEqual(1, summary.PromptEchoReviews);
                    Assert.AreEqual(1, summary.TextUnchangedNeedsReview);
                }
            }
        }

        [TestMethod]
        public async Task MixedBlockKeepsSkippedParagraphsAndEchoedHeadingInPlace()
        {
            const string separators = "\r\n  42 \t\v***\u2028 \t\r";
            var handler = new Handler();
            handler.Reply = prompt => handler.Inputs.Count == 1 ? "开始" : prompt;
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync("Go" + separators + "End", Settings(), CancellationToken.None);
                CollectionAssert.AreEqual(new[] { "Go", "End", "End" }, handler.Inputs);
                Assert.AreEqual("开始" + separators + "End", result.Text);
                Assert.IsTrue(result.Changed && result.NeedsReview);
                Assert.AreEqual(1, result.PromptEchoReviews);
            }
        }
    }
}
