using System;
using System.Collections.Generic;
using System.IO;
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
        [DataRow("=", "韩语")]
        [DataRow("=", "自动检测")]
        [DataRow("＝", "韩语")]
        [DataRow("→", "韩语")]
        [DataRow("->", "韩语")]
        [DataRow("\t", "韩语")]
        [DataRow(",", "韩语")]
        [DataRow("：", "韩语")]
        public async Task SavedGlossaryReachesAllHostTextPaths(string separator, string language)
        {
            var path = Path.GetTempFileName();
            try
            {
                var store = new SettingsStore(path);
                var saved = Settings();
                saved.Glossary = $"\uFEFFsource{separator}target\r\n  모바일 {separator} Mobile \r\n모듈{separator}Module";
                store.Save(saved);
                var settings = store.Load();
                Assert.AreEqual(saved.Glossary, settings.Glossary);
                settings.SourceLanguage = language;
                settings.TargetLanguage = "简体中文";
                settings.MaxParallelCells = 1;
                var handler = new Handler();
                var writes = new List<string>();
                using (var pump = OfficeUiDispatcherTests.StartPumpingSta())
                using (var client = new TranslationClient(handler))
                {
                    var context = new TranslationClient.ContextTranslator(client, settings);
                    Task<TranslationResult> Translate(string text, CancellationToken token) =>
                        client.TranslateDetailedAsync(text, settings, token);
                    var selection = new FormattedText("모바일\r모듈");
                    selection.AddRun(1, (_, __) => { });
                    selection.AddRun(5, (_, __) => { });
                    selection.AddRun(6, (_, __) => { });
                    var word = new[] { new WordTextTarget(selection, r => writes.Add(r.Text)),
                        new WordTextTarget("모듈", writes.Add) };
                    await WordTextTranslation.RunAsync(word, settings, new TranslationTaskSummary(2), 0, Translate,
                        CancellationToken.None, _ => { }, pump.Dispatcher, (key, current, total) => key, context);
                    var cells = new[] { new ExcelTextTarget("모바일", (value, _) => writes.Add(value)),
                        new ExcelTextTarget("모듈", (value, _) => writes.Add(value)) };
                    await ExcelTextTranslation.RunAsync(cells, settings, new TranslationTaskSummary(2), Translate,
                        CancellationToken.None, _ => { }, pump.Dispatcher, context);
                    // PowerPoint uses this path for both selected text and whole shapes.
                    var shape = new FormattedText("모바일");
                    shape.AddRun(1, (_, __) => { });
                    shape.AddRun(3, (_, __) => { });
                    var result = await shape.TranslateAsync(Translate, CancellationToken.None, context);
                    Assert.AreEqual("Mobile", result.Text);
                    CollectionAssert.AreEqual(new[] { 2, 6 }, result.RunEnds);
                    CollectionAssert.AreEqual(new[] { "Mobile\rModule", "Module", "Mobile", "Module" }, writes);
                    Assert.AreEqual(0, handler.Inputs.Count);
                }
            }
            finally { File.Delete(path); }
        }

        [TestMethod]
        public void GlossaryIsDirectionalAndIgnoresMultiColumnRows()
        {
            var terms = new TextGlossary("Mobile=모바일\n韩语\t中文\t모듈\tModule\n原词=译名");
            Assert.AreEqual("모바일", terms.TargetFor("Mobile"));
            Assert.IsNull(terms.TargetFor("모바일"));
            Assert.IsNull(terms.TargetFor("모듈"));
            Assert.IsNull(terms.TargetFor("原词"));
        }

        [TestMethod]
        public void ContextGroupsRespectLanguageLengthCountAndLocalBoundaries()
        {
            var settings = Settings();
            settings.Glossary = "모듈=Module";
            using (var client = new TranslationClient(new Handler()))
            {
                var context = new TranslationClient.ContextTranslator(client, settings);
                var items = new[] { "DRAM 억 Gb", "용량", "English", "다음", new string('가', 20),
                    "제목", "123", "내용", "※", "모듈", "끝", "값" };
                var sizes = new List<int>();
                for (var i = 0; i < items.Length;)
                {
                    var size = context.GroupSize(i, items.Length, j => items[j]);
                    sizes.Add(size);
                    i += size;
                }
                CollectionAssert.AreEqual(new[] { 2, 1, 1, 1, 1, 1, 1, 1, 1, 2 }, sizes);
                Assert.AreEqual(8, context.GroupSize(0, 9, _ => "값"));
                Assert.AreEqual(5, context.GroupSize(0, 8, _ => new string('가', 19)));
            }
        }

        [TestMethod]
        public async Task RejectsAddedQuestionInTechnicalLabelAndRetriesOnlyThatPart()
        {
            var replies = new Queue<string>(new[] {
                "DRAM 亿 Gb，您需要更多信息吗？⟦OT_SEG_01⟧容量", "⟦OT_KEEP_0001⟧ 亿 ⟦OT_KEEP_0002⟧" });
            var handler = new Handler { Reply = _ => replies.Dequeue() };
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            using (var client = new TranslationClient(handler))
            {
                var context = new TranslationClient.ContextTranslator(client, settings);
                var result = await context.TranslateTextAsync("DRAM 억 Gb\r용량", CancellationToken.None);
                Assert.AreEqual("DRAM 亿 Gb\r容量", result.Text);
                Assert.AreEqual(2, handler.Inputs.Count);
                Assert.IsFalse(result.NeedsReview);
            }
        }

        [TestMethod]
        public async Task MergedKoreanRunsKeepFormattingAndLocalDefenses()
        {
            var handler = new Handler { Reply = _ => "译文：DRAM 亿 Gb\n⟦OT_SEG_01⟧\n翻译结果：容量" };
            var settings = Settings();
            settings.Glossary = "모듈=Module";
            var runs = new[] { " DRAM 억 Gb ", "용량", " 123 ", "※", "모듈" };
            var content = new FormattedText(string.Concat(runs));
            var spans = new List<(int, int)>();
            var end = 0;
            foreach (var run in runs)
                content.AddRun(end += run.Length, (start, length) => spans.Add((start, length)));
            using (var client = new TranslationClient(handler))
            {
                var context = new TranslationClient.ContextTranslator(client, settings);
                var result = await content.TranslateAsync((text, token) =>
                    client.TranslateDetailedAsync(text, settings, token), CancellationToken.None, context);
                Assert.AreEqual(" DRAM 亿 Gb 容量 123 ※Module", result.Text);
                Assert.IsFalse(result.NeedsReview);
                content.Apply(result, result.Text.Length);
                CollectionAssert.AreEqual(new[] { (0, 11), (11, 2), (13, 5), (18, 1), (19, 6) }, spans);
                CollectionAssert.AreEqual(new[] { "DRAM 억 Gb\n⟦OT_SEG_01⟧\n용량" }, handler.Inputs);
                AssertPair(handler.Prompts[0], "韩语", "简体中文");
                StringAssert.Contains(handler.Prompts[0], "⟦OT_SEG_01⟧");
            }
        }

        [DataTestMethod]
        [DataRow("标题和内容")]
        [DataRow("标题⟦OT_SEG_02⟧内容")]
        [DataRow("标题⟦OT_SEG_01⟧内容⟦OT_SEG_02⟧多余")]
        [DataRow("标题⟦OT_SEG_01⟧")]
        public async Task InvalidContextSplitFallsBackToIndividualRequests(string malformed)
        {
            var replies = new Queue<string>(new[] { malformed, "标题", "内容" });
            var handler = new Handler { Reply = _ => replies.Dequeue() };
            using (var client = new TranslationClient(handler))
            {
                var context = new TranslationClient.ContextTranslator(client, Settings());
                var results = await context.TranslateGroupAsync(new[] { "제목", "내용" }, CancellationToken.None);
                Assert.AreEqual("标题", results[0].Text);
                Assert.AreEqual("内容", results[1].Text);
                CollectionAssert.AreEqual(new[] { "제목\n⟦OT_SEG_01⟧\n내용", "제목", "내용" }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task ContextRetriesOnlyEchoAndRestoresInlineGlossaryAndTrailingNote()
        {
            var replies = new Queue<string>(new[] {
                "请翻译以下内容⟦OT_SEG_01⟧请检查⟦OT_KEEP_0001⟧⟦OT_SEG_02⟧용량 (容量)", "请翻译以下内容" });
            var handler = new Handler { Reply = _ => replies.Dequeue() };
            var settings = Settings();
            settings.Glossary = "모듈=Module";
            using (var client = new TranslationClient(handler))
            {
                var context = new TranslationClient.ContextTranslator(client, settings);
                var results = await context.TranslateGroupAsync(new[] { "제목", "모듈 확인", "용량" }, CancellationToken.None);
                Assert.AreEqual("제목", results[0].Text);
                Assert.IsTrue(results[0].NeedsReview);
                Assert.AreEqual(1, results[0].PromptEchoReviews);
                Assert.AreEqual("请检查Module", results[1].Text);
                Assert.AreEqual("용량", results[2].Text);
                Assert.IsFalse(results[1].NeedsReview || results[2].NeedsReview);
                CollectionAssert.AreEqual(new[] { "제목\n⟦OT_SEG_01⟧\n⟦OT_KEEP_0001⟧ 확인\n⟦OT_SEG_02⟧\n용량", "제목" }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task SelectedParagraphsKeepOriginalBreaksAndLongTextUsesSingleRequest()
        {
            var replies = new Queue<string>(new[] { "标题⟦OT_SEG_01⟧内容", "长段落", "容量⟦OT_SEG_01⟧数量" });
            var handler = new Handler { Reply = _ => replies.Dequeue() };
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            var longText = new string('가', 20);
            var text = "제목\r\n내용\v123\r" + longText + "\n용량\r수량";
            using (var client = new TranslationClient(handler))
            {
                var context = new TranslationClient.ContextTranslator(client, settings);
                var content = new FormattedText(text);
                content.AddRun(text.Length, (_, __) => { });
                var result = await content.TranslateAsync((value, token) =>
                    client.TranslateDetailedAsync(value, settings, token), CancellationToken.None, context);
                Assert.AreEqual("标题\r\n内容\v123\r长段落\n容量\r数量", result.Text);
                CollectionAssert.AreEqual(new[] { "제목\n⟦OT_SEG_01⟧\n내용", longText, "용량\n⟦OT_SEG_01⟧\n수량" }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task WordAndExcelCommitOneTranslationPerTarget()
        {
            var handler = new Handler { Reply = _ => "标题⟦OT_SEG_01⟧详细内容" };
            var settings = Settings();
            var writes = new List<string>();
            using (var pump = OfficeUiDispatcherTests.StartPumpingSta())
            using (var client = new TranslationClient(handler))
            {
                var context = new TranslationClient.ContextTranslator(client, settings);
                Task<TranslationResult> Translate(string text, CancellationToken token) =>
                    client.TranslateDetailedAsync(text, settings, token);
                var word = new[] { new WordTextTarget("제목", writes.Add), new WordTextTarget("내용", writes.Add) };
                await WordTextTranslation.RunAsync(word, settings, new TranslationTaskSummary(2), 0, Translate,
                    CancellationToken.None, _ => { }, pump.Dispatcher, (key, current, total) => key, context);
                var cells = new[] { new ExcelTextTarget("제목", (value, _) => writes.Add(value)),
                    new ExcelTextTarget("내용", (value, _) => writes.Add(value)) };
                await ExcelTextTranslation.RunAsync(cells, settings, new TranslationTaskSummary(2), Translate,
                    CancellationToken.None, _ => { }, pump.Dispatcher, context);
                CollectionAssert.AreEqual(new[] { "标题", "详细内容", "标题", "详细内容" }, writes);
                Assert.AreEqual(2, handler.Inputs.Count);
            }
        }

        [DataTestMethod]
        [DataRow("모바일", "Mobile")]
        [DataRow("모듈", "Module")]
        public async Task WholeGlossaryTermBypassesProvider(string source, string target)
        {
            var handler = new Handler { Reply = _ => target };
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            settings.Glossary = "모바일 = Mobile\r\n모듈=Module";
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(target, result.Text);
                Assert.IsTrue(result.Changed);
                Assert.IsFalse(result.NeedsReview);
                Assert.AreEqual(0, handler.Inputs.Count);
            }
        }

        [DataTestMethod]
        [DataRow("모바일", "Mobile")]
        [DataRow("모듈", "Module")]
        public async Task GlossaryTermInsideKoreanSentenceSurvivesTranslation(string source, string target)
        {
            var handler = new Handler { Reply = _ => "译文：请检查" + source + "。" };
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            settings.Glossary = "모바일=Mobile\n모듈=Module";
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync("이 " + source + "을 확인하세요.", settings, CancellationToken.None);
                Assert.AreEqual("请检查" + target + "。", result.Text);
                Assert.IsFalse(result.NeedsReview);
                CollectionAssert.AreEqual(new[] { "이 ⟦OT_KEEP_0001⟧을 확인하세요." }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task GlossaryTermsKeepParagraphSeparatorsAndFormattedRunLengths()
        {
            var handler = new Handler { Reply = _ => "译文：请检查⟦OT_KEEP_0001⟧和⟦OT_KEEP_0002⟧。" };
            var settings = Settings();
            settings.Glossary = "모바일=Mobile\n모듈=Module";
            const string heading = " 모바일\r\n모듈\v";
            var content = new FormattedText(heading + "모듈과 모듈을 확인하세요.");
            var spans = new List<(int, int)>();
            content.AddRun(heading.Length, (start, length) => spans.Add((start, length)));
            content.AddRun(content.Text.Length, (start, length) => spans.Add((start, length)));
            using (var client = new TranslationClient(handler))
            {
                var result = await content.TranslateAsync((text, token) =>
                    client.TranslateDetailedAsync(text, settings, token), CancellationToken.None);
                Assert.AreEqual(" Mobile\r\nModule\v请检查Module和Module。", result.Text);
                Assert.IsFalse(result.NeedsReview);
                Assert.AreEqual(1, handler.Prompts.Count);
                AssertPair(handler.Prompts[0], "韩语", "简体中文");
                content.Apply(result, result.Text.Length);
                CollectionAssert.AreEqual(new[] { (0, 16), (16, 17) }, spans);
            }
        }

        [TestMethod]
        public async Task GlossaryTermsSurviveRepeatedPromptEchoWithoutCachingUntranslatedProse()
        {
            var handler = new Handler();
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            settings.Glossary = "모바일=Mobile\n모듈=Module";
            using (var client = new TranslationClient(handler))
            {
                for (var run = 1; run <= 2; run++)
                {
                    var result = await client.TranslateDetailedAsync("모바일 모듈을 확인하세요.", settings, CancellationToken.None);
                    Assert.AreEqual("Mobile Module을 확인하세요.", result.Text);
                    Assert.IsTrue(result.Changed && result.NeedsReview);
                    Assert.IsFalse(result.FromCache);
                    Assert.AreEqual(1, result.PromptEchoReviews);
                    Assert.AreEqual(run * 2, handler.Inputs.Count);
                }
            }
        }

        [TestMethod]
        public async Task GlossaryTermAcrossChunkBoundaryIsKeptIntact()
        {
            // A long chunk needs at least twelve target-script letters to pass completeness checks.
            const string translated = "请检查今天的会议记录和报告";
            var handler = new Handler { Reply = _ => "译文：" + translated };
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            settings.MaxCharactersPerChunk = 500;
            settings.Glossary = "모바일=Mobile";
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(new string('가', 499) + "모바일", settings, CancellationToken.None);
                Assert.AreEqual(translated + "Mobile", result.Text);
                Assert.IsFalse(result.NeedsReview);
                CollectionAssert.AreEqual(new[] { new string('가', 499) }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task ShortFormattedRuns_KeepSymbolsAndWhitespace_RetryEchoAndCleanLabels()
        {
            var handler = new Handler();
            handler.Reply = prompt => handler.Inputs.Count == 1 ? prompt :
                handler.Inputs.Count == 2 ? "译文：我" : "OK（好的）";
            var content = new FormattedText("I  123%\tOK");
            var spans = new List<(int, int)>();
            foreach (var end in new[] { 3, 8, 10 })
                content.AddRun(end, (start, length) => spans.Add((start, length)));

            using (var client = new TranslationClient(handler))
            {
                var settings = Settings();
                var result = await content.TranslateAsync((text, token) =>
                    client.TranslateDetailedAsync(text, settings, token), CancellationToken.None);
                CollectionAssert.AreEqual(new[] { "I", "I", "OK" }, handler.Inputs);
                Assert.AreEqual("我  123%\tOK", result.Text);
                Assert.IsTrue(result.Changed);
                Assert.IsFalse(result.NeedsReview);
                content.Apply(result, result.Text.Length);
                CollectionAssert.AreEqual(new[] { (0, 3), (3, 5), (8, 2) }, spans);
            }
        }

        [TestMethod]
        public async Task ShortFormattedRuns_KeepRepeatedEchoSourceAndReportPartialReview()
        {
            var handler = new Handler { Reply = prompt => prompt };
            var content = new FormattedText("I go");
            content.AddRun(2, (start, length) => { });
            content.AddRun(4, (start, length) => { });
            using (var client = new TranslationClient(handler))
            {
                var settings = Settings();
                handler.Reply = prompt => handler.Inputs.Count <= 2 ? prompt : "去";
                var result = await content.TranslateAsync((text, token) =>
                    client.TranslateDetailedAsync(text, settings, token), CancellationToken.None);
                Assert.AreEqual("I 去", result.Text);
                Assert.IsTrue(result.Changed);
                Assert.IsTrue(result.NeedsReview);
                Assert.AreEqual(1, result.PromptEchoReviews);
            }
        }

        [DataTestMethod]
        [DataRow("오늘 회의는 오후 세 시에 시작합니다.", "韩语", "简体中文", "今天的会议下午三点开始。")]
        [DataRow("会议下午三点开始。", "简体中文", "英语", "The meeting starts at three.")]
        [DataRow("The meeting starts at three.", "英语", "简体中文", "会议下午三点开始。")]
        [DataRow("会議は午後三時に始まります。", "日语", "简体中文", "会议下午三点开始。")]
        [DataRow("네", "韩语", "简体中文", "是")]
        [DataRow("中", "简体中文", "英语", "Middle")]
        [DataRow("I", "英语", "简体中文", "我")]
        [DataRow("あ", "日语", "简体中文", "啊")]
        [DataRow("設定を", "日语", "简体中文", "设置")]
        [DataRow("1. 완료!", "韩语", "简体中文", "1. 完成！")]
        [DataRow("A한", "韩语", "简体中文", "A韩")]
        [DataRow("OK (中)", "英语", "简体中文", "好（中）")]
        public async Task AutomaticSourceSendsExplicitPair(string source, string language, string target, string expected)
        {
            var handler = new Handler { Reply = _ => expected };
            var settings = Settings();
            settings.TargetLanguage = target;
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(expected, result.Text);
                CollectionAssert.AreEqual(new[] { source }, handler.Inputs);
                AssertPair(handler.Prompts[0], language, target);
                Assert.AreEqual("自动检测", settings.SourceLanguage);
            }
        }

        private static void AssertPair(string prompt, string language, string target)
        {
            StringAssert.Contains(prompt, $"将输入中的{language}内容翻译成{target}");
            Assert.IsFalse(prompt.Contains("自动") || prompt.Contains("识别") || prompt.Contains("检测"));
        }

        [TestMethod]
        public async Task AutomaticSourceSeparatesLanguagesAndKeepsPairOnProtectedRetry()
        {
            var handler = new Handler();
            handler.Reply = prompt => handler.Inputs.Count == 1 ? prompt :
                handler.Inputs.Count == 2 ? "标题⟦OT_KEEP_0001⟧摘要" : "结束";
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync("제목\r요약\r\nEnd", Settings(), CancellationToken.None);
                Assert.AreEqual("标题\r摘要\r\n结束", result.Text);
                Assert.AreEqual(3, handler.Prompts.Count);
                AssertPair(handler.Prompts[0], "韩语", "简体中文");
                AssertPair(handler.Prompts[1], "韩语", "简体中文");
                AssertPair(handler.Prompts[2], "英语", "简体中文");
            }
        }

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
        [DataRow("W/Bond", "W/Bond（金线键合/线焊）", "W/Bond")]
        [DataRow("W/Bond", "  W/Bond (金线键合)  ", "W/Bond")]
        [DataRow("TEST", "用户提供原文为“TEST” 翻译结果：测试", "测试")]
        [DataRow("TEST", "用户提供的原文是：TEST\n译文: 测试", "测试")]
        [DataRow("Translation: TEST", "用户提供原文为“Translation: TEST” 翻译结果：测试", "测试")]
        [DataRow("TEST", "原文：TEST 译文：测试", "测试")]
        [DataRow("TEST", "翻译结果：测试", "测试")]
        [DataRow("TEST", "译文: 测试", "测试")]
        [DataRow("TEST", "  Translation: Test (测试)", "Test (测试)")]
        [DataRow("TEST", "TRANSLATION RESULT：测试", "测试")]
        [DataRow("TEST", "翻譯結果：測試", "測試")]
        [DataRow("TEST", "测试（试验）", "测试（试验）")]
        [DataRow("TEST", "测试 (试验)", "测试 (试验)")]
        [DataRow("TEST", "测试（试验）完成。", "测试（试验）完成。")]
        [DataRow("TEST", "测试报告中的译文：测试", "测试报告中的译文：测试")]
        [DataRow("Original: TEST", "原文：测试", "原文：测试")]
        [DataRow("The test was successful", "The test was successful (测试成功)", "The test was successful (测试成功)")]
        [DataRow("The test passed.", "测试通过了。", "测试通过了。")]
        [DataRow("The test passed.", "The test passed.（测试通过了。）", "The test passed.（测试通过了。）")]
        [DataRow("W/Bond", "W/Bond（金线键合）和线焊", "W/Bond（金线键合）和线焊")]
        public async Task CleansOnlyModelAddedOutputFormatting(string source, string reply, string expected)
        {
            var handler = new Handler { Reply = _ => reply };
            using (var client = new TranslationClient(handler))
            {
                var settings = Settings();
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(expected, result.Text);
                Assert.IsFalse(result.NeedsReview);
                var cached = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(expected, cached.Text);
                Assert.IsTrue(cached.FromCache);
                CollectionAssert.AreEqual(new[] { source }, handler.Inputs);
            }
        }

        [DataTestMethod]
        [DataRow("PKG 设备正常", 1)]
        [DataRow("设备正常", 2)]
        public async Task CleansMixedLanguageOutputBeforeCheckingProtectedTerms(string firstBody, int expectedCalls)
        {
            const string source = "PKG 장비 정상";
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1
                ? "用户提供原文为“" + source + "” 翻译结果：" + firstBody
                : "译文：" + handler.Inputs[1].Replace("장비 정상", "设备正常");
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual("PKG 设备正常", result.Text);
                Assert.IsFalse(result.NeedsReview);
                Assert.AreEqual(expectedCalls, handler.Inputs.Count);
            }
        }

        [DataTestMethod]
        [DataRow("翻译结果： ")]
        [DataRow("译文：只输出完整译文")]
        [DataRow("用户提供原文为“TEST”")]
        [DataRow("TEST")]
        public async Task InvalidOutputRetriesWithCleanup(string firstReply)
        {
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? firstReply : "Translation: 测试";
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync("TEST", Settings(), CancellationToken.None);
                Assert.AreEqual("测试", result.Text);
                Assert.IsFalse(result.NeedsReview);
                CollectionAssert.AreEqual(new[] { "TEST", "TEST" }, handler.Inputs);
            }
        }

        [DataTestMethod]
        [DataRow("译文：")]
        [DataRow("Translation: Output only the translation.")]
        public async Task RepeatedInvalidOutputKeepsOriginalForReview(string reply)
        {
            var handler = new Handler { Reply = _ => reply };
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync("TEST", Settings(), CancellationToken.None);
                Assert.AreEqual("TEST", result.Text);
                Assert.IsTrue(result.NeedsReview);
                Assert.IsFalse(result.Changed);
                CollectionAssert.AreEqual(new[] { "TEST", "TEST" }, handler.Inputs);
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
                AssertPair(handler.Prompts[1], "英语", "简体中文");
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
