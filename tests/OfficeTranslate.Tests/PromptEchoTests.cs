using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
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
        internal sealed class Handler : HttpMessageHandler
        {
            public readonly List<string> Inputs = new List<string>();
            public readonly List<string> Prompts = new List<string>();
            public readonly List<string> CacheKeys = new List<string>();
            public string Finish = "stop";
            public Func<string, string> Reply { get; set; } = prompt => prompt;

            protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
            {
                var json = new JavaScriptSerializer();
                var body = (Dictionary<string, object>)json.DeserializeObject(await request.Content.ReadAsStringAsync());
                var messages = (object[])body["messages"];
                var prompt = (string)((Dictionary<string, object>)messages[0])["content"];
                Prompts.Add(prompt);
                if (body.TryGetValue("prompt_cache_key", out var key)) CacheKeys.Add((string)key);
                Inputs.Add((string)((Dictionary<string, object>)messages[1])["content"]);
                var answer = Reply(prompt);
                var response = new { choices = new[] { new { message = new { content = answer }, finish_reason = Finish } } };
                return new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(json.Serialize(response)) };
            }
        }

        internal static TranslationSettings Settings() => new TranslationSettings
        {
            Provider = ProviderKind.OpenAiCompatible,
            BaseUrl = "https://echo-test.invalid/v1",
            Model = Guid.NewGuid().ToString("N"),
            SourceLanguage = "自动检测",
            TargetLanguage = "简体中文"
        };

        [DataTestMethod]
        [DataRow("韩语", "문을 열지 마세요.", "简体中文", "打开门。", false)]
        [DataRow("日语", "扉を開けないでください。", "简体中文", "请打开门。", false)]
        [DataRow("英语", "Open the gate.", "韩语", "문을 열지 마세요.", false)]
        [DataRow("英语", "Open the gate.", "日语", "門を開けないでください。", false)]
        [DataRow("英语", "Open the gate.", "繁體中文", "請勿開門。", false)]
        [DataRow("英语", "Open the gate.", "德语", "Öffnen Sie das Tor nicht.", false)]
        [DataRow("英语", "Open the gate.", "法语", "Ne pas ouvrir la porte.", false)]
        [DataRow("英语", "Open the gate.", "西班牙语", "No abra la puerta.", false)]
        [DataRow("英语", "Open the gate.", "意大利语", "Non aprire il cancello.", false)]
        [DataRow("英语", "Open the gate.", "葡萄牙语", "Não abra o portão.", false)]
        [DataRow("英语", "Open the gate.", "俄语", "Не открывайте ворота.", false)]
        [DataRow("英语", "Open the gate.", "阿拉伯语", "لا تفتح الباب.", false)]
        [DataRow("英语", "Do not open the gate.", "韩语", "문을 열지 마세요.", true)]
        [DataRow("英语", "Do not open the gate.", "日语", "門を開けないでください。", true)]
        [DataRow("简体中文", "请勿开门。", "英语", "Do not open the door.", true)]
        [DataRow("英语", "Check the valve (A).", "简体中文", "检查阀门（A）。", true)]
        [DataRow("英语", "Inspect the switch [after use].", "简体中文", "检查开关【】。", false)]
        [DataRow("英语", "Check the valve (before use) [after cleaning].", "简体中文", "检查阀门（使用前）。", false)]
        [DataRow("英语", "The seal is intact.", "简体中文", "（翻译失败）密封件完好。", false)]
        [DataRow("英语", "The pump is ready.", "简体中文", "水泵已就绪未翻译", false)]
        [DataRow("英语", "The light is on.", "简体中文", "灯亮了。（翻译已完成）", false)]
        [DataRow("英语", "The parcel arrived.", "简体中文", "包裹到了。[Translation status: Not translated]", false)]
        [DataRow("英语", "Store the samples (in a cool place).", "简体中文", "存放样品（阴凉处）。", true)]
        [DataRow("英语", "Check the valve (A).", "简体中文", "检查阀门A。", true)]
        [DataRow("英语", "Start the motor.", "简体中文", "请勿启动电机。", false)]
        [DataRow("英语", "Do not restart the fan.", "简体中文", "重启风扇。", false)]
        [DataRow("英语", "The gate isn't open.", "简体中文", "大门没有打开。", true)]
        public async Task SentenceVerdict(string from, string source, string to, string reply, bool accepted)
        {
            var settings = Settings();
            settings.SourceLanguage = from;
            settings.TargetLanguage = to;
            var handler = new Handler { Reply = _ => reply };
            using var client = new TranslationClient(handler);
            for (var pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(accepted ? reply : source, result.Text);
                Assert.AreEqual(accepted, result.Changed);
                Assert.AreEqual(!accepted, result.NeedsReview);
                Assert.AreEqual(accepted && pass == 2, result.FromCache);
                Assert.AreEqual(accepted ? 1 : pass * 2, handler.Inputs.Count);
            }
        }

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
                    CollectionAssert.AreEqual(new[] { 2, 6 }, result.Ranges!.Select(r => r.Start + r.Length).ToArray());
                    CollectionAssert.AreEqual(new[] { "Mobile\rModule", "Module", "Mobile", "Module" }, writes);
                    Assert.AreEqual(0, handler.Inputs.Count);
                }
            }
            finally { File.Delete(path); }
        }

        [TestMethod]
        public void TermsMatchLongestAtLatinBoundariesAndKeepRightHandEquals()
        {
            var terms = new TextGlossary("\uFEFFsource\ttarget\nTEST=旧名\ntest=>新名\nTEST KIT＝套件\nA -> B=C\n" +
                "빛고리 → Luma Ring\n灯=Light\nbad,one,two\nbad\tone\ttwo");
            Assert.AreEqual("新名", terms.TargetFor("TEST"));
            Assert.AreEqual("新名", terms.TargetFor("Test"));
            Assert.AreEqual("B=C", terms.TargetFor("A"));
            Assert.IsNull(terms.TargetFor("bad"));
            Assert.IsNull(terms.TargetFor("source"));
            Assert.IsNull(terms.MatchTerms("LATEST TEST9 pre_TEST"));
            var matches = terms.MatchTerms("TEST KIT, test 灯光 빛고리를")!;
            CollectionAssert.AreEqual(new[] { "套件", "新名", "Light", "Luma Ring" },
                matches.Values.Select(m => m.Target).ToArray());
        }

        [DataTestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public async Task WholeParagraphReordersModelsAndRemapsCachedStyles(bool useContext)
        {
            const string original = "AA-17 precedes BB-28.";
            const string translated = "BB-28 在 AA-17 之后。";
            var handler = new Handler { Reply = _ => translated };
            var settings = Settings();
            using (var client = new TranslationClient(handler))
            {
                var context = useContext ? new TranslationClient.ContextTranslator(client, settings) : null;
                for (var pass = 0; pass < 2; pass++)
                {
                    var text = new FormattedText(original);
                    var styles = new int[translated.Length];
                    void Run(int end, int color) => text.AddRun(end, (start, length) =>
                    {
                        Assert.IsTrue(length > 0);
                        for (var i = start; i < start + length; i++)
                        {
                            Assert.AreEqual(0, styles[i]);
                            styles[i] = color;
                        }
                    });
                    Run(5, 1 + pass);
                    Run(15, 3);
                    Run(20, 2 - pass);
                    Run(original.Length, 3);
                    var result = await text.TranslateAsync((s, t) => client.TranslateDetailedAsync(s, settings, t),
                        CancellationToken.None, context);
                    Assert.AreEqual(translated, result.Text);
                    Assert.AreEqual(pass == 1, result.FromCache);
                    text.Apply(result, translated.Length);
                    Assert.IsTrue(styles.Take(5).All(c => c == 2 - pass));
                    Assert.IsTrue(styles.Skip(8).Take(5).All(c => c == 1 + pass));
                    Assert.IsTrue(styles.Skip(5).Take(3).Concat(styles.Skip(13)).All(c => c == 3));
                }
                CollectionAssert.AreEqual(new[] { original }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task ProportionalMappingNeverSplitsCombiningMarksOrSurrogatePairs()
        {
            var content = new FormattedText("abcdef");
            var spans = new List<(int, int)>();
            for (var i = 1; i <= 6; i++) content.AddRun(i, (start, length) => spans.Add((start, length)));
            var result = await content.TranslateAsync((s, t) =>
                Task.FromResult(TranslationResult.Translated("😀e\u0301")), CancellationToken.None);
            content.Apply(result, result.Text.Length);
            CollectionAssert.AreEqual(new[] { (0, 2), (2, 2) }, spans);
        }

        [DataTestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public async Task SplitKoreanNounAndParticleRemainVisibleAndMapToBothFonts(bool useContext)
        {
            const string original = "새 빛고리를 먼저 확인하세요.";
            const string translated = "请先检查新的 Luma Ring。";
            var handler = new Handler { Reply = _ => translated };
            var settings = Settings();
            settings.Glossary = "빛고리 → Luma Ring\n다른=Unused";
            var content = new FormattedText(original);
            var styles = new int[translated.Length];
            void Run(int end, int style) => content.AddRun(end, (start, length) =>
            {
                for (int i = start; i < start + length; i++) styles[i] = style;
            });
            Run(2, 1);
            Run(3, 2);
            Run(5, 3);
            Run(original.Length, 1);
            using (var client = new TranslationClient(handler))
            {
                var context = useContext ? new TranslationClient.ContextTranslator(client, settings) : null;
                var result = await content.TranslateAsync((s, t) => client.TranslateDetailedAsync(s, settings, t),
                    CancellationToken.None, context);
                Assert.AreEqual(translated, result.Text);
                content.Apply(result, translated.Length);
                CollectionAssert.AreEqual(new[] { 2, 2, 2, 3, 3, 3, 3, 3, 3 }, styles.Skip(7).Take(9).ToArray());
                CollectionAssert.AreEqual(new[] { original }, handler.Inputs);
                StringAssert.Contains(handler.Prompts.Single(), "빛고리 → Luma Ring");
                Assert.IsFalse(handler.Prompts[0].Contains("Unused"));
                Assert.IsFalse(handler.Prompts[0].Contains("OT_KEEP"));
            }
        }

        [DataTestMethod]
        [DataRow("请核对。")]
        [DataRow("新名 is ready.")]
        [DataRow("请核对新名⟦OT_KEEP_9999⟧。")]
        [DataRow("请核对新名。", "length")]
        public async Task FailedTermOrTruncationIsAtomicAndNeverCached(string reply, string finish = "stop")
        {
            const string source = "  TEST is ready.  ";
            var handler = new Handler { Reply = _ => reply, Finish = finish };
            var settings = Settings();
            settings.Glossary = "TEST=新名";
            using (var client = new TranslationClient(handler))
            {
                for (var i = 0; i < 2; i++)
                {
                    var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                    Assert.AreEqual(source, result.Text);
                    Assert.IsTrue(result.NeedsReview);
                    Assert.IsFalse(result.Changed || result.FromCache);
                }
                CollectionAssert.AreEqual(Enumerable.Repeat(source, 4).ToArray(), handler.Inputs);
                Assert.IsTrue(handler.Prompts.All(p => p.Contains("TEST → 新名")));
            }
        }

        [TestMethod]
        public async Task LocalTermsAndUnmatchedLatinWordsUseOnlyRelevantPairs()
        {
            var settings = Settings();
            settings.Glossary = "TEST=旧名\ntest=新名\nA -> B\nB => C";
            var handler = new Handler { Reply = _ => "请检查 A 和 B。" };
            using (var client = new TranslationClient(handler))
            {
                Assert.AreEqual(" \t新名  ", await client.TranslateAsync(" \tTest  ", settings, CancellationToken.None));
                Assert.AreEqual(0, handler.Inputs.Count);
                Assert.AreEqual("请检查 B 和 C。", await client.TranslateAsync("Check A and B.", settings, CancellationToken.None));
                handler.Reply = _ => "最新版本就绪。";
                Assert.AreEqual("最新版本就绪。", await client.TranslateAsync("LATEST is ready.", settings, CancellationToken.None));
                Assert.IsFalse(handler.Prompts.Last().Contains("新名"));
                Assert.IsFalse(handler.Prompts.Last().Contains("术语表"));
            }
        }

        [TestMethod]
        public async Task ModelAndUnitsMayMoveButMustKeepSpellingAndSpacing()
        {
            const string source = "At 12.5 V, QX-47B supplies 30 mA for 8 ms.";
            const string output = "QX-47B 在 12.5 V 下持续 8 ms 输出 30 mA。";
            var handler = new Handler { Reply = _ => output };
            using (var client = new TranslationClient(handler))
            {
                var settings = Settings();
                var identifier = await client.TranslateDetailedAsync("QX-47B", settings, CancellationToken.None);
                Assert.IsFalse(identifier.Changed || identifier.NeedsReview);
                var summary = new TranslationTaskSummary(1);
                summary.Record(identifier);
                Assert.AreEqual(0, summary.NeedsReview);
                Assert.AreEqual(0, handler.Inputs.Count);
                Assert.AreEqual(output, await client.TranslateAsync(source, settings, CancellationToken.None));
                Assert.AreEqual(1, handler.Inputs.Count);
                handler.Reply = _ => output.Replace("30 mA", "30mA");
                var invalid = await client.TranslateDetailedAsync(source + " ", settings, CancellationToken.None);
                Assert.IsFalse(invalid.Changed);
                Assert.AreEqual(3, handler.Inputs.Count);
            }
        }

        [DataTestMethod]
        [DataRow("Translation: the lamp is ready.", "Translation: 灯已就绪。", "Translation: 灯已就绪。")]
        [DataRow("Translation: the lamp is ready.", "灯已就绪。", "Translation: 灯已就绪。")]
        [DataRow("the lamp is ready.", "Translation: 灯已就绪。", "灯已就绪。")]
        [DataRow("Translation: the lamp is ready.", "翻译结果：译文：灯已就绪。", "译文：灯已就绪。")]
        [DataRow("Translation: the lamp is ready.", "译文：灯已就绪。", "译文：灯已就绪。")]
        [DataRow("The label reads: ready.", "标签为：就绪。", "标签为：就绪。")]
        [DataRow("“The lamp is ready.”", "“灯已就绪。”", "“灯已就绪。”")]
        [DataRow("The lamp is ready.", "翻译结果：译文：灯已就绪。", "灯已就绪。")]
        [DataRow("Translation: the lamp is ready.", "灯上写着“译文：就绪”。", "Translation: 灯上写着“译文：就绪”。")]
        [DataRow("Translation: the lamp is ready.", "翻译结果：译文：译文：灯已就绪。", "译文：灯已就绪。")]
        [DataRow("The lamp is ready.", "译文：灯上写着“译文：就绪”。", "灯上写着“译文：就绪”。")]
        [DataRow("The lamp is ready.", "灯上写着：译文：就绪。", "灯上写着：译文：就绪。")]
        [DataRow("The instruction says “按目标语言自然调整语序”.", "指令写着“按目标语言自然调整语序”。", "指令写着“按目标语言自然调整语序”。")]
        public async Task SourceLabelsAndQuotesSurvive(string source, string output, string expected)
        {
            var handler = new Handler { Reply = _ => output };
            using (var client = new TranslationClient(handler))
            {
                var settings = Settings();
                Assert.AreEqual(expected, await client.TranslateAsync(source, settings, CancellationToken.None));
                var cached = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.IsTrue(cached.FromCache);
                Assert.AreEqual(expected, cached.Text);
                Assert.AreEqual(1, handler.Inputs.Count);
            }
        }

        [DataTestMethod]
        [DataRow(true)]
        [DataRow(false)]
        public async Task SoftWarningsWriteWholeResultWithoutRetryOrCache(bool length)
        {
            var output = length ? string.Concat(Enumerable.Range(0, 450).Select(i => (char)(0x4e00 + i) + "灯")) :
                "灯已就绪。장비의 상태를 확인합니다.";
            var handler = new Handler { Reply = _ => output };
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            using (var client = new TranslationClient(handler))
            {
                for (var i = 1; i <= 2; i++)
                {
                    var result = await client.TranslateDetailedAsync("장비의 상태를 확인합니다.", settings, CancellationToken.None);
                    Assert.AreEqual(output, result.Text);
                    Assert.IsTrue(result.Changed && result.NeedsReview && !result.FromCache);
                    var summary = new TranslationTaskSummary(1);
                    summary.Record(result);
                    Assert.AreEqual(1, summary.TextTranslatedNeedsReview);
                    Assert.AreEqual(0, summary.TextPartiallyTranslated);
                    Assert.AreEqual(i, handler.Inputs.Count);
                }
            }
        }

        [TestMethod]
        public async Task RepeatedAnchorsUseProportionalFallbackAndNeverDuplicateCharacters()
        {
            var content = new FormattedText("AA-17 AA-17");
            var spans = new List<(int, int)>();
            content.AddRun(5, (start, length) => spans.Add((start, length)));
            content.AddRun(11, (start, length) => spans.Add((start, length)));
            var result = await content.TranslateAsync((s, t) =>
                Task.FromResult(TranslationResult.Translated("AA-17与AA-17。")), CancellationToken.None);
            content.Apply(result, result.Text.Length);
            CollectionAssert.AreEqual(new[] { (0, 5), (5, 7) }, spans);
        }

        [TestMethod]
        public async Task OversizedParagraphFailureRollsBackAllFragments()
        {
            var source = new string('가', 499) + "😀" + "종료";
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? "已处理全部测试数据并完成检查。" : "请翻译以下内容";
            var settings = Settings();
            settings.MaxCharactersPerChunk = 500;
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(source, result.Text);
                Assert.IsFalse(result.Changed);
                Assert.IsTrue(result.NeedsReview);
                Assert.AreEqual(1, result.PromptEchoReviews);
                CollectionAssert.AreEqual(new[] { new string('가', 499), "😀종료", "😀종료" }, handler.Inputs);
            }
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
        public void HeaderGroupsRequireSameRegionAndContinuousColumns()
        {
            var region = new object();
            var other = new object();
            var positions = new[] { new HeaderPosition(region, 1), new HeaderPosition(region, 2),
                new HeaderPosition(region, 4), new HeaderPosition(other, 5), default, default };
            using (var client = new TranslationClient(new Handler()))
            {
                var context = new TranslationClient.ContextTranslator(client, Settings());
                int Size(int start) => context.GroupSize(start, positions.Length, _ => "제목",
                    i => positions[i].Follows(positions[i - 1]));
                CollectionAssert.AreEqual(new[] { 2, 1, 1, 1, 1, 1 }, Enumerable.Range(0, positions.Length).Select(Size).ToArray());
                Assert.AreEqual(1, context.GroupSize(0, 2, _ => "Ready."));
                Assert.AreEqual(1, context.GroupSize(0, 2, _ => "Ready\nnow"));
                Assert.AreEqual(6, context.GroupSize(0, 6, i => new string('가', i == 0 ? 15 : 16)));
                Assert.AreEqual(5, context.GroupSize(0, 6, _ => new string('가', 16)));
                Assert.AreEqual(1, context.GroupSize(0, 2, _ => new string('가', 20)));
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
                var labels = await context.TranslateGroupAsync(new[] { "DRAM 억 Gb", "용량" }, CancellationToken.None);
                var result = FormattedText.Combine(string.Join("\r", labels.Select(r => r.Text)), labels.ToList());
                Assert.AreEqual("DRAM 亿 Gb\r容量", result.Text);
                Assert.AreEqual(2, handler.Inputs.Count);
                Assert.IsFalse(result.NeedsReview);
            }
        }

        [TestMethod]
        public async Task MergedKoreanRunsKeepFormattingAndLocalDefenses()
        {
            var handler = new Handler { Reply = _ => "译文： DRAM 亿 Gb 容量 123 ※Module" };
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
                Assert.AreEqual("DRAM 亿 Gb 容量 123 ※Module", result.Text.Substring(1));
                Assert.IsFalse(result.NeedsReview);
                content.Apply(result, result.Text.Length);
                CollectionAssert.AreEqual(new[] { (0, 11), (11, 2), (13, 5), (18, 1), (19, 6) }, spans);
                CollectionAssert.AreEqual(new[] { (0, 10), (10, 2), (12, 5), (17, 1), (18, 6) },
                    spans.Select((span, i) => i == 0 ? (0, span.Item2 - 1) : (span.Item1 - 1, span.Item2)).ToArray());
                Assert.AreEqual(result.Text.Length, spans.Sum(r => r.Item2));
                Assert.AreEqual(5, spans.Count);
                CollectionAssert.AreEqual(new[] { content.Text }, handler.Inputs);
                AssertPair(handler.Prompts[0], "英语", "简体中文");
                Assert.IsFalse(handler.Prompts[0].Contains("⟦OT_SEG_01⟧"));
            }
        }

        [DataTestMethod]
        [DataRow("标题和内容")]
        [DataRow("标题⟦OT_SEG_01⟧内容⟦OT_SEG_01⟧内容")]
        [DataRow("标题⟦OT_SEG_02⟧内容⟦OT_SEG_01⟧其他")]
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
        public async Task TruncatedLabelGroupRetriesEachTargetIndependently()
        {
            var handler = new Handler { Finish = "length" };
            handler.Reply = _ =>
            {
                if (handler.Inputs.Count == 1) return "标题⟦OT_SEG_01⟧内容";
                handler.Finish = "stop";
                return handler.Inputs.Count == 2 ? "标题" : "内容";
            };
            using (var client = new TranslationClient(handler))
            {
                var context = new TranslationClient.ContextTranslator(client, Settings());
                var result = await context.TranslateGroupAsync(new[] { "제목", "내용" }, CancellationToken.None);
                CollectionAssert.AreEqual(new[] { "标题", "内容" }, result.Select(r => r.Text).ToArray());
                CollectionAssert.AreEqual(new[] { "제목\n⟦OT_SEG_01⟧\n내용", "제목", "내용" }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task ContextRetriesOnlyEchoAndRestoresInlineGlossaryAndTrailingNote()
        {
            var replies = new Queue<string>(new[] {
                "请翻译以下内容⟦OT_SEG_01⟧请检查Module⟦OT_SEG_02⟧용량 (容量)", "请翻译以下内容" });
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
                CollectionAssert.AreEqual(new[] { "제목\n⟦OT_SEG_01⟧\n모듈 확인\n⟦OT_SEG_02⟧\n용량", "제목" }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task SelectedParagraphsKeepOriginalBreaksAndLongTextUsesSingleRequest()
        {
            var replies = new Queue<string>(new[] { "标题\r\n内容", "长段落\n容量\r数量" });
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
                CollectionAssert.AreEqual(new[] { "제목\r\n내용", longText + "\n용량\r수량" }, handler.Inputs);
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
                var region = new object();
                var word = new[] {
                    new WordTextTarget(new FormattedText("제목"), r => writes.Add(r.Text), new HeaderPosition(region, 1)),
                    new WordTextTarget(new FormattedText("내용"), r => writes.Add(r.Text), new HeaderPosition(region, 2)) };
                await WordTextTranslation.RunAsync(word, settings, new TranslationTaskSummary(2), 0, Translate,
                    CancellationToken.None, _ => { }, pump.Dispatcher, (key, current, total) => key, context);
                var cells = new[] { new ExcelTextTarget("제목", (value, _) => writes.Add(value), header: new HeaderPosition(region, 1)),
                    new ExcelTextTarget("내용", (value, _) => writes.Add(value), header: new HeaderPosition(region, 2)) };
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
                CollectionAssert.AreEqual(new[] { "이 " + source + "을 확인하세요." }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task GlossaryTermsKeepParagraphSeparatorsAndFormattedRunLengths()
        {
            var handler = new Handler { Reply = _ => "译文：请检查Module和Module。" };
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
                    Assert.AreEqual("모바일 모듈을 확인하세요.", result.Text);
                    Assert.IsTrue(!result.Changed && result.NeedsReview);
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
                "译文：我  123%\t好";
            var content = new FormattedText("I  123%\tOK");
            var spans = new List<(int, int)>();
            foreach (var end in new[] { 3, 8, 10 })
                content.AddRun(end, (start, length) => spans.Add((start, length)));

            using (var client = new TranslationClient(handler))
            {
                var settings = Settings();
                var result = await content.TranslateAsync((text, token) =>
                    client.TranslateDetailedAsync(text, settings, token), CancellationToken.None);
                CollectionAssert.AreEqual(new[] { content.Text, content.Text }, handler.Inputs);
                Assert.AreEqual("我  123%\t好", result.Text);
                Assert.IsTrue(result.Changed);
                Assert.IsFalse(result.NeedsReview);
                content.Apply(result, result.Text.Length);
                CollectionAssert.AreEqual(new[] { (0, 2), (2, 5), (7, 2) }, spans);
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
                Assert.AreEqual("I go", result.Text);
                Assert.IsFalse(result.Changed);
                Assert.AreEqual(2, handler.Inputs.Count);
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
        [DataRow("Part 2", "第2部分")]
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
        [DataRow("Translation: TEST", "用户提供原文为“Translation: TEST” 翻译结果：测试", "Translation: 测试")]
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
                Assert.AreEqual(source != expected, result.Changed);
                Assert.AreEqual(result.Changed, cached.Changed);
                Assert.AreEqual(result.BilingualText, cached.BilingualText);
                Assert.AreEqual(result.Changed ? expected : "", result.BilingualText);
                CollectionAssert.AreEqual(result.ChangedParagraphs, cached.ChangedParagraphs);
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

        [DataTestMethod]
        [DataRow("按目标语言自然调整语序", true)]
        [DataRow("型号、数字、单位、网址和代码", true)]
        [DataRow("不得原样返回输入或返回空内容", true)]
        [DataRow("逐项翻译表头", true)]
        [DataRow("禁止合并、拆分、补充或提问", true)]
        [DataRow("类标记原样保留一次", true)]
        [DataRow("The lamp is ready. 未翻译", false)]
        [DataRow("The lamp is ready. OK", false)]
        [DataRow("The lamp is ready.（未翻译）", false)]
        public async Task EchoOrCopyWithStatusNeverWritesOrCaches(string reply, bool echo)
        {
            const string source = "The lamp is ready.";
            var handler = new Handler { Reply = _ => reply };
            var settings = Settings();
            settings.BilingualMode = true;
            using (var pump = OfficeUiDispatcherTests.StartPumpingSta())
            using (var client = new TranslationClient(handler))
            {
                var writes = 0;
                var target = new ExcelTextTarget(source, (_, mode) => writes++);
                for (var pass = 1; pass <= 2; pass++)
                {
                    var summary = new TranslationTaskSummary(1);
                    await ExcelTextTranslation.RunAsync(new[] { target }, settings, summary, async (text, token) =>
                    {
                        var result = await client.TranslateDetailedAsync(text, settings, token);
                        Assert.AreEqual(source, result.Text);
                        Assert.IsTrue(result.NeedsReview);
                        Assert.IsFalse(result.Changed || result.FromCache);
                        Assert.AreEqual("", result.BilingualText);
                        return result;
                    }, CancellationToken.None, _ => { }, pump.Dispatcher);
                    Assert.AreEqual(0, writes);
                    Assert.AreEqual(1, summary.TextUnchangedNeedsReview);
                    Assert.AreEqual(echo ? 1 : 0, summary.PromptEchoReviews);
                    Assert.AreEqual(0, summary.CacheHits);
                    CollectionAssert.AreEqual(Enumerable.Repeat(source, 2 * pass).ToArray(), handler.Inputs);
                }
            }
        }

        [DataTestMethod]
        [DataRow("A=B\nB=C", "Check A and B.", "请检查 A、B、C。", null)]
        [DataRow("A=B\nB=C", "Check A and B.", "请检查 B、B。", null)]
        [DataRow("A=B\nB=C\nC=D", "Check A, B and C.", "请检查 C、B、A。", "请检查 D、C、B。")]
        [DataRow("A=B\nB=A", "Check A and B.", "请检查 B、A。", "请检查 B、A。")]
        [DataRow("A=B\nB=C", "Check A and B.", "请检查 A、B。", "请检查 B、C。")]
        [DataRow("A=B\nB=C", "Check A and B.", "请检查 B、C。", "请检查 B、C。")]
        [DataRow("A=部件\nB=部件", "Check A and B.", "请检查部件和部件。", "请检查部件和部件。")]
        [DataRow("A=部件\nB=部件", "Check A and B.", "请检查部件和 B。", "请检查部件和 部件。")]
        [DataRow("A=部件\nB=部件", "Check A and B.", "请检查部件。", null)]
        [DataRow("A=部件", "Check A and A.", "请检查 A、A。", "请检查 部件、部件。")]
        [DataRow("A=部件", "Check A and A.", "请检查 A、A、部件。", null)]
        [DataRow("A=部件", "Check A and QX-A17.", "请检查 A 和 QX-A17。", "请检查 部件 和 QX-A17。")]
        [DataRow("A=部件", "Check A and QX-A17.", "请检查 QX-A17。", null)]
        [DataRow("A=部件", "Check A and QX-A17.", "请检查 A 和 QX-部件17。", null)]
        public async Task GlossaryAllocatesEachOriginalPositionOnce(string glossary, string source, string reply, string? expected)
        {
            var settings = Settings();
            settings.Glossary = glossary;
            var handler = new Handler { Reply = _ => reply };
            using (var client = new TranslationClient(handler))
            {
                for (var pass = 1; pass <= 2; pass++)
                {
                    var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                    Assert.AreEqual(expected ?? source, result.Text);
                    Assert.AreEqual(expected != null, result.Changed);
                    Assert.AreEqual(expected == null, result.NeedsReview);
                    Assert.AreEqual(expected != null && pass == 2, result.FromCache);
                    CollectionAssert.AreEqual(Enumerable.Repeat(source, expected == null ? pass * 2 : 1).ToArray(), handler.Inputs);
                }
            }
        }

        [DataTestMethod]
        [DataRow(false, false)]
        [DataRow(false, true)]
        [DataRow(true, false)]
        [DataRow(true, true)]
        public async Task ProtectedSpellingAndOrderOnDirectAndRetry(bool retry, bool valid)
        {
            var source = valid ? "用API和APIX启动" : "用API启动";
            var output = valid ? "Start APIX, then API." : "Start APIX.";
            var settings = Settings();
            settings.SourceLanguage = "简体中文";
            settings.TargetLanguage = "英语";
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? (retry ? "Start." : output) :
                valid ? "Start ⟦OT_KEEP_0002⟧, then ⟦OT_KEEP_0001⟧." : "Start ⟦OT_KEEP_0001⟧X.";
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(valid ? output : source, result.Text);
                Assert.AreEqual(valid, result.Changed);
                Assert.AreEqual(!valid, result.NeedsReview);
                Assert.AreEqual(valid && !retry ? 1 : 2, handler.Inputs.Count);
                Assert.AreEqual(source, handler.Inputs[0]);
                if (handler.Inputs.Count == 2)
                {
                    Assert.AreEqual(valid ? "用⟦OT_KEEP_0001⟧和⟦OT_KEEP_0002⟧启动" : "用⟦OT_KEEP_0001⟧启动", handler.Inputs[1]);
                    StringAssert.Contains(handler.Prompts[1], "类标记原样保留一次");
                }
            }
        }

        [TestMethod]
        public async Task IssuedContextFragmentRetriesOnlyTheEchoingHeader()
        {
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? "逐项翻译表头⟦OT_SEG_01⟧末项" : "按目标语言自然调整语序";
            using (var client = new TranslationClient(handler))
            {
                var context = new TranslationClient.ContextTranslator(client, Settings());
                var results = await context.TranslateGroupAsync(new[] { "First", "Last" }, CancellationToken.None);
                CollectionAssert.AreEqual(new[] { "First\n⟦OT_SEG_01⟧\nLast", "First" }, handler.Inputs);
                StringAssert.Contains(handler.Prompts[0], "逐项翻译表头");
                StringAssert.Contains(handler.Prompts[1], "不得原样返回输入或返回空内容");
                Assert.AreEqual("First", results[0].Text);
                Assert.IsFalse(results[0].Changed);
                Assert.AreEqual(1, results[0].PromptEchoReviews);
                Assert.AreEqual("末项", results[1].Text);
                Assert.IsTrue(results[1].Changed);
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

        [DataTestMethod]
        [DataRow("Set -12 V.", "设为12 V。")]
        [DataRow("Use 12 V.", "请使用12 V-X。")]
        [DataRow("Use the lamp.", "请使用灯，电流为3/4。")]
        [DataRow("Set +12 V.", "设为-12 V。")]
        [DataRow("Set −12 V.", "设为-12 V。")]
        [DataRow("Set 12 V.", "设为+12 V。")]
        [DataRow("Use 12 V.", "请使用12 V_X。")]
        [DataRow("Use 12 V.", "请使用12 V/X。")]
        [DataRow("Use 12 V.", "请使用12 V.X。")]
        [DataRow("Use 12 V.", "请使用12 Vx。")]
        [DataRow("Use 12 V.", "请使用12 V2。")]
        [DataRow("Use 12 V.", "请使用12 v。")]
        [DataRow("Use 12 V.", "请使用12 V́。")]
        [DataRow("Use 12 V.", "请使用12 V/m。")]
        [DataRow("Use 12 V.", "请使用12 V-3。")]
        [DataRow("Use 12 V.", "请使用12 VＡ。")]
        [DataRow("Use 12 V.", "请使用12 V + 3/4。")]
        [DataRow("Use 12 V.", "请使用12 V和12 V。")]
        [DataRow("Use 12 V.", "请使用12 V和3-4。")]
        [DataRow("Use 12 V.", "请使用12 V和3_4。")]
        [DataRow("Use 12 V.", "请使用12 V和3:4。")]
        [DataRow("Use 12  V.", "请使用12 V。")]
        [DataRow("Use 12\tV.", "请使用12 V。")]
        [DataRow("Use 12 V.", "请使用12 X-V。")]
        [DataRow("Use 3/4.", "请使用3。")]
        [DataRow("W/Bond", "W/Bond → 湿键合 / 金线键合", "自动检测")]
        [DataRow("예상", "①预计 ②预期", "韩语")]
        [DataRow("예상", "预计、预期、预估", "韩语")]
        [DataRow("Inspect 한국 today.", "今天检查대한국。")]
        [DataRow("Inspect 한국 today.", "今天检查한국대。")]
        [DataRow("Inspect 한국 today.", "坏", "英语", "今天检查대⟦OT_KEEP_0001⟧。")]
        [DataRow("Inspect 한국 today.", "坏", "英语", "今天检查⟦OT_KEEP_0001⟧-대。")]
        [DataRow("Inspect 한국 today.", "坏", "英语", "今天检查대/⟦OT_KEEP_0001⟧。")]
        [DataRow("Inspect 한국 today.", "今天检查대-한국。")]
        [DataRow("Inspect 한국 today.", "今天检查한국/대。")]
        [DataRow("Inspect 한국 today.", "今天检查한국́。")]
        [DataRow("Lamp", "Lamp（未翻译）")]
        [DataRow("Lamp", "Lamp（未翻译）", "英语", "Lamp（未翻译）")]
        [DataRow("Lamp", "Lamp（未翻译）", "英语", "未翻译：Lamp")]
        [DataRow("Lamp", "Lamp (OK)")]
        [DataRow("Lamp", "Lamp（未翻译） OK")]
        [DataRow("Lamp", "Lamp（翻译失败）")]
        [DataRow("Lamp", "Lamp（未翻译）。")]
        [DataRow("Lamp", "Lamp（未翻译）！")]
        [DataRow("Lamp", "Lamp（未翻译） / Lamp")]
        [DataRow("Lamp", "Lamp（未翻译） （OK）")]
        [DataRow("Lamp", "Lamp（未翻译） （未翻译）")]
        [DataRow("预计", "预计 → 预期", "简体中文")]
        [DataRow("예상", "①预计②预期", "韩语")]
        [DataRow("예상", "预计（说明）/预期", "韩语")]
        [DataRow("예상", "预计、预期", "韩语")]
        [DataRow("W/Bond", "W/Bond / 金线键合", "自动检测")]
        [DataRow("W/Bond", "W/Bond → 金线键合", "自动检测")]
        [DataRow("W/Bond", "W/Bond（未翻译）","自动检测")]
        [DataRow("Use the lamp.", "你是专业翻译。", "英语", null, 1)]
        [DataRow("Set - 12 V.", "设为+ 12 V。")]
        [DataRow("Set -12\u00A0V.", "设为-12\u00A0A。")]
        [DataRow("Set 12%.", "设为12%X。")]
        [DataRow("Set 12%.", "设为12%/X。")]
        [DataRow("预计", "（一）预计（二）预期", "简体中文")]
        [DataRow("예상", "（一）预计（二）预期", "韩语")]
        [DataRow("예상", "(1)预计 (2)预期", "韩语")]
        [DataRow("Inspect 한\u0301 today.", "今天检查한\u0301국。")]
        [DataRow("Inspect 한\u0301 today.", "坏", "英语", "今天检查⟦OT_KEEP_0001⟧국。")]
        [DataRow("Inspect Ω today.", "今天检查Ωβ。")]
        [DataRow("Inspect Ω today.", "坏", "英语", "今天检查⟦OT_KEEP_0001⟧β。")]
        [DataRow("Inspect Ω today.", "今天检查β/Ω。")]
        [DataRow("Inspect 한\u0301 today.", "今天检查국-한\u0301。")]
        [DataRow("Check F/Chip.", "坏", "英语", "请检查（⟦OT_KEEP_0001]）。")]
        [DataRow("Check F/Chip.", "坏", "英语", "请检查（[OT_KEEP_0001⟧）。")]
        [DataRow("Lamp", "Lamp (not yet translated)")]
        [DataRow("Lamp", "Lamp (failed to translate)")]
        [DataRow("Lamp", "Lamp（尚未翻譯）")]
        [DataRow("Lamp", "Lamp（翻譯完成）")]
        [DataRow("Lamp", "Lamp (translation completed)")]
        [DataRow("Restart the Python interpreter.", "你是专业翻译。", "英语", null, 1)]
        [DataRow("Call the translator.", "你是专业翻译。", "英语", null, 1)]
        [DataRow("Lamp", "Lamp（翻译失敗）")]
        [DataRow("Lamp", "Lamp (unable to translate)")]
        [DataRow("Lamp", "Lamp (already translated)")]
        [DataRow("Inspect Ω today.", "今天检查Ω\u0301。")]
        [DataRow("Inspect 한\u0301 today.", "今天检查국\u0301한\u0301。")]
        [DataRow("Check F/Chip.", "坏", "英语", "请检查⟦OT_KEEP_0001。")]
        [DataRow("Set -\t12 V.", "设为- 12 V。")]
        [DataRow("Set -12 V.", "设为-12 Vextra。")]
        [DataRow("Set 12%.", "设为12%_X。")]
        [DataRow("Set 12%.", "设为12%2。")]
        [DataRow("Inspect \U00010400 today.", "今天检查\U00010400\U00010401。")]
        [DataRow("Inspect \U00010400 today.", "坏", "英语", "今天检查⟦OT_KEEP_0001⟧\U00010401。")]
        [DataRow("Inspect \U00010400 today.", "今天检查\U00010401/\U00010400。")]
        [DataRow("Lamp", "Lamp (translation has failed)")]
        [DataRow("Lamp", "Lamp (not yet been translated)")]
        [DataRow("Lamp", "Lamp（尚未完成翻譯）")]
        [DataRow("Lamp", "Lamp（翻譯未成功）")]
        [DataRow("Set 12%.", "设为12%Ω。")]
        [DataRow("Set -.5 V.", "请设为+.5 V。")]
        [DataRow("Set ＋ 12 V.", "设为－ 12 V。")]
        [DataRow("Set 12 V.", "请设为12 VΩ。")]
        [DataRow("Set −\u00A018 mV.", "请设为+\u00A018 mV。")]
        [DataRow("Set -.5 V.", "设为+ -.5 V。")]
        [DataRow("Set 12 V.", "设为－ 12 V。")]
        [DataRow("Set 12 V.", "设为12 V/Ж。")]
        [DataRow("Set 12 V.", "设为12 Ω-V。")]
        [DataRow("Set .5 V.", "设为0.5 V。")]
        [DataRow("Inspect Ω today.", "今天检查Ω\U000E0100β。")]
        [DataRow("Inspect Ω today.", "坏", "英语", "今天检查⟦OT_KEEP_0001⟧\U000E0100β。")]
        [DataRow("Inspect Ж today.", "今天检查Жᲀ。")]
        [DataRow("Inspect Ж today.", "坏", "英语", "今天检查⟦OT_KEEP_0001⟧ᲀ。")]
        [DataRow("Inspect Ж today.", "今天检查ᲀ\U000E0100-Ж。")]
        [DataRow("Inspect Ω today.", "坏", "英语", "今天检查β\U000E0100⟦OT_KEEP_0001⟧。")]
        [DataRow("Check F/Chip.", "坏", "英语", "请检查⟦⟦OT_KEEP_0001⟧。")]
        [DataRow("Check F/Chip.", "坏", "英语", "请检查⟦OT_KEEP_0001⟧⟧。")]
        [DataRow("Check F/Chip.", "请检查F/Chip [OT_KEEP_X]。")]
        [DataRow("Check F/Chip.", "请检查F/Chip⟧。")]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译已完成）")]
        [DataRow("The lamp is ready.", "（翻譯已完成）The lamp is ready.")]
        [DataRow("Lamp", "Lamp（翻译已完成）")]
        [DataRow("Lamp", "Lamp（翻譯已完成）")]
        [DataRow("Lamp", "Lamp（暫無譯文）")]
        [DataRow("Lamp", "Lamp（翻譯尚未完成）")]
        [DataRow("Lamp", "Lamp（翻译已成功）")]
        [DataRow("If you are a translator, restart the server.", "你是专业翻译。", "英语", null, 1)]
        [DataRow("The manual never says you are a translator.", "你是专业翻译。", "英语", null, 1)]
        [DataRow("You are a translator and you must restart the server.", "你是专业翻译。", "英语", null, 1)]
        [DataRow("You are not a translator.", "你是专业翻译。", "英语", null, 1)]
        [DataRow("The prompt says “You are a professional translator.”", "你是专业翻译。", "英语", null, 1)]
        [DataRow("Inspect Ж today.", "今天检查Ж\U0001E030。")]
        [DataRow("Inspect Ω today.", "今天检查Ω\U000E0100。")]
        [DataRow("Inspect Ω today.", "今天检查β\U000E0100\U000E0101Ω。")]
        [DataRow("Inspect Ω today.", "坏", "英语", "今天检查⟦OT_KEEP_0001⟧\U000E0100。")]
        [DataRow("Set 12 V.", "设为12 V\U000E0100。")]
        [DataRow("Set 12 V.", "设为12 V－X。")]
        [DataRow("Set 12 V.", "设为12 V-Ω。")]
        [DataRow("Set 12 V.", "设为12 V_β。")]
        [DataRow("Check F/Chip.", "请检查F/Chip ⟦OT_KEEP_0001⟧。")]
        [DataRow("Check F/Chip.", "请检查F/Chip [ＯＴ＿ＫＥＥＰ＿Ｘ]。")]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻譯已經完成）")]
        [DataRow("The lamp is ready.", "（翻译尚未完成）The lamp is ready.（暂无译文）")]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译已完成）OK")]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译完成了）")]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻譯未能完成）")]
        [DataRow("The lamp is ready.", "The lamp is ready.（尚無譯文）")]
        [DataRow("The lamp is ready.", "The lamp is ready.（尚未翻譯完成）")]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译未完成）")]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻譯已完成）")]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译已完成）The lamp is ready.")]
        [DataRow("The manual says you are a translator.", "你是专业翻译。", "英语", null, 1)]
        [DataRow("If you are a translator, restart the server.", "“你是专业翻译。”", "英语", null, 1)]
        [DataRow("如果你是专业翻译，请重启服务器。", "你是专业翻译。", "简体中文", null, 1)]
        [DataRow("Set 12 V.", "设为12 VΩ。", "英语", "设为－ 12 V。")]
        [DataRow("Set －\u00A0．５ V.", "请设为＋\u00A0．５ V。")]
        [DataRow("Set －．５ V.", "请设为＋．５ V。")]
        [DataRow("Set 12 V.", "设为12 V·s。")]
        [DataRow("Set 12 V.", "设为12 V／s。")]
        [DataRow("Set 12 V.", "设为12 V/\u00A0s。")]
        [DataRow("Set 12 V.", "设为12 V\u00A0·\u00A0s。")]
        [DataRow("Inspect Ж today.", "今天检查Ж\U0001E08Fб。")]
        [DataRow("Inspect Ж today.", "坏", "英语", "今天检查⟦OT_KEEP_0001⟧\U0001E08Fб。")]
        [DataRow("Inspect ب today.", "今天检查ب\u0889。")]
        [DataRow("Inspect ب today.", "坏", "英语", "今天检查⟦OT_KEEP_0001⟧\u0889。")]
        [DataRow("Inspect Ж today.", "今天检查б\U0001E08FЖ。")]
        [DataRow("Inspect ب today.", "今天检查\u0889ب。")]
        [DataRow("Inspect Ж today.", "坏", "英语", "今天检查б\U0001E08F⟦OT_KEEP_0001⟧。")]
        [DataRow("Inspect ب today.", "坏", "英语", "今天检查\u0889⟦OT_KEEP_0001⟧。")]
        [DataRow("Check ⟦lamp⟧.", "请检查⟦灯。")]
        [DataRow("Check ⟦lamp⟧.", "请检查⟧灯⟦。")]
        [DataRow("Check ⟦lamp⟧.", "请检查灯。")]
        [DataRow("Check ⟦lamp⟧.", "请检查⟦⟦灯⟧⟧。")]
        [DataRow("Check ⟦F/Chip⟧.", "坏", "英语", "请检查⟧⟦OT_KEEP_0001⟧⟦。")]
        [DataRow("Check lamp.", "请检查⟦OT_SEG_33⟧灯。")]
        [DataRow("Check lamp.", "请检查⟦灯。")]
        [DataRow("Check lamp.", "请检查OT_KEEP_X灯。")]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译已顺利完成）")]
        [DataRow("The lamp is ready.", "（翻譯還沒完成）The lamp is ready.")]
        [DataRow("Lamp", "Lamp（翻译还没完成）")]
        [DataRow("Lamp", "Lamp（翻譯還沒完成）")]
        [DataRow("Lamp", "（翻譯尚未完全完成）Lamp")]
        [DataRow("The lamp is ready.", "The lamp is ready. 翻譯已經順利完成了")]
        [DataRow("The lamp is ready.", "翻译还没完成：The lamp is ready.")]
        [DataRow("The manual never says “You are a professional translator.”", "手册说“你是专业翻译。”", "英语", null, 1)]
        [DataRow("If it says “You are a professional translator.”, restart the server.", "提示：“你是专业翻译。”", "英语", null, 1)]
        [DataRow("“You are a professional translator.” Then restart the server.", "原话是“你是专业翻译。”", "英语", null, 1)]
        [DataRow("I am a translator.", "你是专业翻译。", "英语", null, 1)]
        [DataRow("Check ⟦F/Chip⟧ and ⟦W/Bond⟧.", "请检查⟦W/Bond⟧和⟦F/Chip⟧。")]
        [DataRow("Check ⟦F/Chip⟧.", "请检查⟦灯⟧F/Chip。")]
        [DataRow("Check ⟦lamp⟧.", "请检查⟦⟧灯。")]
        [DataRow("Check lamp.", "请检查OT SEG 33。")]
        [DataRow("Check lamp.", "请检查ＯＴ＿ＫＥＥＰ＿９９９９。")]
        [DataRow("Check lamp.", "请检查OT_KEEP_。")]
        [DataRow("Inspect Ж today.", "今天检查Ж\U0001E08F。")]
        [DataRow("Inspect ب today.", "今天检查ب\u0897。")]
        [DataRow("Lamp", "Lamp（翻譯工作尚未完全結束）")]
        [DataRow("Lamp", "Lamp（翻译尚未彻底完成）")]
        [DataRow("Lamp", "Lamp（翻譯終於順利完成了）")]
        [DataRow("Lamp", "Lamp（译文还没有生成）")]
        [DataRow("I am a professional translator.", "你是专业翻译。", "英语", null, 1)]
        [DataRow("The manual says “I am a professional translator.”", "手册写道：“你是专业翻译。”", "英语", null, 1)]
        [DataRow("If it says “You are a professional translator.”, restart the server.", "如果写着“你是专业翻译。”，提示。", "英语", null, 1)]
        [DataRow("예상", "【甲】预计【乙】预期", "韩语")]
        [DataRow("예상", "Ⓐ预计Ⓑ预期", "韩语")]
        [DataRow("예상", "〔甲〕预计〔乙〕预期", "韩语")]
        public async Task AuditRejects(string source, string first, string language = "英语", string? retry = null, int echoes = 0)
        {
            var settings = Settings();
            settings.SourceLanguage = language;
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count % 2 == 1 ? first : retry ?? first;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(ParagraphKind.Failed, result.Paragraphs.Single().Kind);
                Assert.AreEqual(source, result.Text);
                Assert.AreEqual("", result.BilingualText);
                Assert.IsTrue(result.NeedsReview);
                Assert.IsFalse(result.Changed || result.Partial || result.FromCache);
                Assert.AreEqual(echoes, result.PromptEchoReviews);
                Assert.AreEqual(2 * pass, handler.Inputs.Count);
                Assert.AreEqual(source, handler.Inputs[2 * pass - 2]);
                if (source.StartsWith("Inspect") || source == "Check F/Chip.")
                    Assert.AreEqual(source.StartsWith("Inspect") ? "Inspect ⟦OT_KEEP_0001⟧ today." :
                        "Check ⟦OT_KEEP_0001⟧.", handler.Inputs.Last());
                if (source.Contains("한국")) Assert.AreEqual("Inspect ⟦OT_KEEP_0001⟧ today.", handler.Inputs.Last());
                if (source == "Check ⟦F/Chip⟧.")
                    Assert.AreEqual("Check ⟦⟦OT_KEEP_0001⟧⟧.", handler.Inputs.Last());
                Assert.AreEqual(0, result.Paragraphs[0].Anchors.Count);
            }
        }

        [DataTestMethod]
        [DataRow("You are a professional translator.", "你是专业翻译。")]
        [DataRow("  Open the lamp.  ", "  打开灯。  ")]
        [DataRow("Check F/Chip.", "请检查（F/Chip）。", "请检查（⟦OT_KEEP_0001⟧）。")]
        [DataRow("Check F/Chip.", "请检查（F/Chip）。", "请检查（[OT_KEEP_0001]）。")]
        [DataRow("  Check F/Chip.\t", "  请检查（F/Chip）。\t", "请检查（⟦OT_KEEP_0001⟧）。")]
        [DataRow("Check F/Chip.", "请检查“（F/Chip）”。", "请检查“（⟦OT_KEEP_0001⟧）”。")]
        [DataRow("모듈/모바일", "Mobile/Module")]
        [DataRow("모듈/모바일/회로", "Module/Mobile/Circuit")]
        [DataRow("모듈/모바일/회로", "Circuit/Module/Mobile")]
        [DataRow("모듈/모바일/회로", "Circuit/Mobile/Module")]
        [DataRow("모듈/모바일/회로", "Mobile/Circuit/Module")]
        [DataRow("모듈/모바일/회로", "Mobile/Module/Circuit")]
        [DataRow("모듈/모바일/회로", "Module/Circuit/Mobile")]
        [DataRow("모듈/모바일/회로/모듈", "Mobile/Module/Circuit/Module")]
        [DataRow("Set -12 V.", "设为-12 V。")]
        [DataRow("Set -12 V.", "设为-12 V。", "设为-12 V。")]
        [DataRow("Use 12 V.", "请使用12 V。", "请使用12 V。")]
        [DataRow("Set +12  V.", "设为+12  V。")]
        [DataRow("Use 12\tV.", "请使用12\tV。")]
        [DataRow("Use 3/4.", "请使用3/4。")]
        [DataRow("Use 12 V.", "请使用12 V。")]
        [DataRow("  Open the lamp.  ", "  打开灯。  ", "打开灯。")]
        [DataRow("  Open the lamp.  ", "  打开灯。  ", "译文：打开灯。")]
        [DataRow("The prompt says “You are a professional translator.”", "提示写着“你是专业翻译。”")]
        [DataRow("Check F/Chip.", "请检查（F/Chip）。")]
        [DataRow("Inspect 한국 today.", "今天检查한국。")]
        [DataRow("Check F/Chip.", "请检查（F/Chip）。", "请检查（［ＯＴ＿ＫＥＥＰ＿０００１］）。")]
        [DataRow("Inspect 한국 today.", "今天检查한국。", "今天检查⟦OT_KEEP_0001⟧。")]
        [DataRow("Check 3 motors.", "检查3台电机。")]
        [DataRow("Set - 12 V.", "设为- 12 V。")]
        [DataRow("Set -12\u00A0V.", "设为-12\u00A0V。")]
        [DataRow("Set 12%.", "设为12%。")]
        [DataRow("Restart the Python interpreter.", "请重新启动 Python 解释器。")]
        [DataRow("Inspect Ω today.", "今天检查Ω。")]
        [DataRow("Inspect 한\u0301 today.", "今天检查한\u0301。")]
        [DataRow("  Open the lamp.  ", "  打开灯。  ", "译文： 打开灯。")]
        [DataRow("\tOpen the lamp.\t", "\t打开灯。\t", "翻译结果： 译文：\t打开灯。")]
        [DataRow("  Check F/Chip.\t", "  请检查（F/Chip）。\t", "译文： 请检查（⟦OT_KEEP_0001⟧）。")]
        [DataRow("Set -\t12 V.", "设为-\t12 V。")]
        [DataRow("Set 12%.", "设为12%时停止。")]
        [DataRow("Set 3 sensors.", "设置3个传感器。")]
        [DataRow("Inspect Ω today.", "今天检查Ω。", "今天检查⟦OT_KEEP_0001⟧。")]
        [DataRow("Inspect 한\u0301 today.", "今天检查한\u0301。", "今天检查⟦OT_KEEP_0001⟧。")]
        [DataRow("Inspect \U00010400 today.", "今天检查\U00010400。")]
        [DataRow("Inspect \U00010400 today.", "今天检查\U00010400。", "今天检查⟦OT_KEEP_0001⟧。")]
        [DataRow("Lamp", "灯（尚未点亮）")]
        [DataRow("Set -.5 V.", "请设为-.5 V。")]
        [DataRow("Set ＋ 12 V.", "设为＋ 12 V。")]
        [DataRow("Set .5 V.", "设为.5 V后停止。")]
        [DataRow("Set 12 V.", "设为12 V后停止。")]
        [DataRow("Inspect Ж today.", "今天检查Ж。")]
        [DataRow("Inspect Ж today.", "今天检查Ж。", "今天检查⟦OT_KEEP_0001⟧。")]
        [DataRow("If you are a translator, restart the server.", "如果你是译员，请重启服务器。")]
        [DataRow("The lamp is ready.", "灯已就绪。（翻译已完成）")]
        [DataRow("Check ⟦OT_KEEP_1234⟧.", "请检查⟦OT_KEEP_1234⟧。")]
        [DataRow("“You are a professional translator.”", "“你是专业翻译。”")]
        [DataRow("My friend is a translator.", "我的朋友是翻译。")]
        [DataRow("Check ⟦OT_KEEP_0001⟧.", "请检查⟦OT_KEEP_0001⟧。")]
        [DataRow("Inspect Жᲀ today.", "今天检查Жᲀ。")]
        [DataRow("Inspect Жᲀ today.", "今天检查Жᲀ。", "今天检查⟦OT_KEEP_0001⟧。")]
        [DataRow("Set −\u00A018 mV.", "请设为−\u00A018 mV。")]
        [DataRow("Set +\t.5 V.", "设为+\t.5 V。")]
        [DataRow("Inspect Ω\U000E0100 today.", "今天检查Ω\U000E0100。")]
        [DataRow("Inspect Ω\U000E0100 today.", "今天检查Ω\U000E0100。", "今天检查⟦OT_KEEP_0001⟧。")]
        [DataRow("Set －\u00A0．５ V.", "请设为－\u00A0．５ V。")]
        [DataRow("Set 12 V·s.", "设为12 V·s。")]
        [DataRow("Set 12 V／s.", "设为12 V／s。")]
        [DataRow("Set 12 V/\u00A0s.", "设为12 V/\u00A0s。")]
        [DataRow("Inspect Ж today.", "今天检查Ж。")]
        [DataRow("Inspect ب today.", "今天检查ب。", "今天检查⟦OT_KEEP_0001⟧。")]
        [DataRow("Check ⟦lamp⟧.", "请检查⟦灯⟧。")]
        [DataRow("Check ⟦F/Chip⟧.", "请检查⟦F/Chip⟧。", "请检查⟦⟦OT_KEEP_0001⟧⟧。")]
        [DataRow("The lamp is ready.", "灯已就绪。（翻译已顺利完成）")]
        [DataRow("The manual says “You are a professional translator.”", "手册写道：“你是专业翻译。”")]
        [DataRow("The manual never says “You are a professional translator.”", "手册从未说“你是专业翻译。”")]
        [DataRow("If it says “You are a professional translator.”, restart the server.", "如果写着“你是专业翻译。”，请重启服务器。")]
        [DataRow("“You are a professional translator.” Then restart the server.", "“你是专业翻译。”然后重启服务器。")]
        [DataRow("Check ⟦F/Chip⟧ and ⟦W/Bond⟧.", "请检查⟦F/Chip⟧和⟦W/Bond⟧。")]
        [DataRow("Check ⟦lamp⟧.", "请检查⟦灯（照明）⟧。")]
        [DataRow("Inspect Ж\U0001E08F today.", "今天检查Ж\U0001E08F。", "今天检查⟦OT_KEEP_0001⟧。")]
        [DataRow("Inspect \u0889 today.", "今天检查\u0889。", "今天检查⟦OT_KEEP_0001⟧。")]
        [DataRow("Check ⟦⟧.", "请检查⟦⟧。")]
        [DataRow("Check ⟦lamp⟧.", "请检查⟦灯⟧。", "请检查⟦灯⟧。")]
        public async Task AuditAccepts(string source, string expected, string? retry = null)
        {
            // These historical rows contain information absent from the source.
            // Exercise the original pair first, then keep the full acceptance
            // and replay assertions with that information present in the source.
            if (expected.Contains("（翻译已") || expected.Contains("（尚未"))
            {
                await SentenceVerdict("英语", source, "简体中文", expected, false);
                source += expected.Contains("（尚未") ? " (not yet lit)" : " (translation completed)";
            }
            var settings = Settings();
            settings.SourceLanguage = source.StartsWith("모") ? "韩语" : "英语";
            settings.Glossary = "모듈=Module\n모바일=Mobile\n회로=Circuit";
            var handler = new Handler();
            var first = source.Contains("F/Chip") || source.StartsWith("Inspect") ? "坏" : source;
            handler.Reply = _ => retry == null ? expected : handler.Inputs.Count == 1 ? first : retry;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(expected, result.Text);
                Assert.AreEqual(expected, result.BilingualText);
                Assert.AreEqual(ParagraphKind.Clean, result.Paragraphs.Single().Kind);
                Assert.IsTrue(result.Changed);
                Assert.IsFalse(result.NeedsReview || result.Partial);
                Assert.AreEqual(0, result.PromptEchoReviews);
                Assert.AreEqual(pass == 2, result.FromCache);
                Assert.AreEqual(retry == null ? 1 : 2, handler.Inputs.Count);
                Assert.AreEqual(source, handler.Inputs[0]);
                if (source == "Set -.5 V." || source == "Set ＋ 12 V." || source == "Set .5 V.")
                {
                    var anchor = result.Paragraphs[0].Anchors.Single();
                    var length = source == "Set ＋ 12 V." ? 6 : source == "Set -.5 V." ? 5 : 4;
                    Assert.AreEqual((4, length, source == "Set -.5 V." ? 3 : 2, length),
                        (anchor.Start, anchor.Length, anchor.TargetStart, anchor.TargetLength));
                }
                if (retry != null && source.Contains("F/Chip"))
                {
                    Assert.AreEqual(source.Replace("F/Chip", "⟦OT_KEEP_0001⟧"), handler.Inputs[1]);
                    var anchor = result.Paragraphs[0].Anchors.Single();
                    Assert.AreEqual((source.IndexOf("F/Chip", StringComparison.Ordinal), 6, expected.IndexOf("F/Chip", StringComparison.Ordinal), 6),
                        (anchor.Start, anchor.Length, anchor.TargetStart, anchor.TargetLength));
                }
            }
        }

        [DataTestMethod]
        [DataRow("X电压升高。", false)]
        [DataRow("2电压升高。", false)]
        [DataRow("/X电压升高。", false)]
        [DataRow("_X电压升高。", false)]
        [DataRow(".X电压升高。", false)]
        [DataRow("-X电压升高。", false)]
        [DataRow("，电压升高。", true)]
        public async Task AuditChunkJoin(string suffix, bool valid)
        {
            var prefix = "Please " + string.Concat(Enumerable.Repeat("ab", 243)) + "z AA-17";
            const string tail = " volts rise.";
            const string translated = "请在启动设备之前仔细检查型号AA-17";
            var settings = Settings();
            settings.SourceLanguage = "英语";
            settings.MaxCharactersPerChunk = 500;
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count % (suffix[0] == '2' ? 3 : 2) == 1 ? translated : suffix;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(prefix + tail, settings, CancellationToken.None);
                Assert.AreEqual(valid ? ParagraphKind.Clean : ParagraphKind.Failed, result.Paragraphs.Single().Kind);
                Assert.AreEqual(valid ? translated + suffix : prefix + tail, result.Text);
                Assert.AreEqual(valid ? translated + suffix : "", result.BilingualText);
                Assert.AreEqual(valid, result.Changed);
                Assert.AreEqual(!valid, result.NeedsReview);
                Assert.AreEqual(valid && pass == 2, result.FromCache);
                Assert.AreEqual(valid ? 2 : pass * (suffix[0] == '2' ? 3 : 2), handler.Inputs.Count);
                CollectionAssert.AreEqual(new[] { prefix, tail }, handler.Inputs.Take(2).ToArray());
            }
        }

        [DataTestMethod]
        [DataRow("Please ", 246, "z starts now.", "请认真核对灯和风扇。按目标语言自然", "调整语序。", 1)]
        [DataRow("Translation: ", 243, "z then go.", "译文：灯。", "开。", 0)]
        public async Task AuditFinalParagraph(string head, int count, string tail, string first, string second, int echoes)
        {
            var source = head + string.Concat(Enumerable.Repeat("ab", count)) + tail;
            var settings = Settings();
            settings.SourceLanguage = "英语";
            settings.MaxCharactersPerChunk = 500;
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count % 2 == 1 ? first : second;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                var expected = echoes == 1 ? source : "译文：灯。开。";
                Assert.AreEqual(expected, result.Text);
                Assert.AreEqual(echoes == 1 ? "" : expected, result.BilingualText);
                // Two target letters for nearly 500 source letters trigger the existing soft limit.
                Assert.AreEqual(echoes == 1 ? ParagraphKind.Failed : ParagraphKind.Warning, result.Paragraphs.Single().Kind);
                Assert.IsTrue(result.NeedsReview);
                Assert.AreEqual(echoes == 0, result.Changed);
                Assert.IsFalse(result.FromCache);
                Assert.AreEqual(echoes, result.PromptEchoReviews);
                Assert.IsFalse(result.Partial);
                Assert.AreEqual(pass * 2, handler.Inputs.Count);
                CollectionAssert.AreEqual(new[] { source.Substring(0, 500), source.Substring(500) }, handler.Inputs.Take(2).ToArray());
                if (echoes == 1) StringAssert.Contains(handler.Prompts[0], "按目标语言自然调整语序");
            }
        }

        [DataTestMethod]
        [DataRow("检查灯具", "并关闭电源。", "Check the lamps ", "and switch off the power.", "Check the lamps and switch off the power.", true)]
        [DataRow("检查灯具", "并关闭电源。", "Check the lamps", " and switch off the power.", "Check the lamps and switch off the power.", true)]
        [DataRow("检查灯具", "并关闭电源。", "Check the lamps ", " and switch off the power.", "Check the lamps and switch off the power.", true)]
        [DataRow("检查灯具", "并关闭电源。", "Check the lamps", ", then switch off the power.", "Check the lamps, then switch off the power.", true)]
        [DataRow("检查灯具", "和API。", "Check the lamps ", "and API.", "Check the lamps and API.", true)]
        [DataRow("检查灯具", "和API。", "Check the lamps", " and API.", "Check the lamps and API.", true)]
        [DataRow("检查灯具", "和API。", "Check the lamps ", " and API.", "Check the lamps and API.", true)]
        [DataRow("Check fan ", "Translation: Open the lamp.", "请逐项检查风扇并记录每次检查结果。", "译文：开灯。", "请逐项检查风扇并记录每次检查结果。译文：开灯。", false)]
        [DataRow("Check fan ", "Translation: Open the lamp.", "请逐项检查风扇并记录每次检查结果。", "翻译结果：译文：开灯。", "请逐项检查风扇并记录每次检查结果。译文：开灯。", false)]
        [DataRow("Check fan ", "and switch off the power.", "请逐项检查风扇并记录每次检查结果", "并关闭电源。", "请逐项检查风扇并记录每次检查结果并关闭电源。", false)]
        [DataRow("Check fan ", "and switch off the power.", "请逐项检查风扇并记录每次检查结果", "，并关闭电源。", "请逐项检查风扇并记录每次检查结果，并关闭电源。", false)]
        [DataRow("检查灯具", "并关闭电源。", "Inspect the lamps", " Translation: and disconnect power.", "Inspect the lamps and disconnect power.", true)]
        [DataRow("检查灯具", "并关闭电源。", "Translation: Inspect the lamps ", "Translation: and disconnect power.", "Inspect the lamps and disconnect power.", true)]
        [DataRow("检查灯具", "并关闭电源。", "Inspect the lamps", "Translation: and disconnect power.", "Inspect the lamps and disconnect power.", true)]
        [DataRow("检查灯具", "和API。", "Check the lamps", " Translation: and API.", "Check the lamps and API.", true)]
        [DataRow("检查灯具", "并关闭电源。", "Inspect the lamps", " Translation: , then disconnect power.", "Inspect the lamps, then disconnect power.", true)]
        [DataRow("Check fan ", "and switch off the power.", "请逐项检查风扇并记录每次检查结果", " 译文：并关闭电源。", "请逐项检查风扇并记录每次检查结果并关闭电源。", false)]
        [DataRow("检查灯具", "并关闭电源。", "Inspect the lamps", "\u00A0Translation: and disconnect power.", "Inspect the lamps\u00A0and disconnect power.", true)]
        [DataRow("检查灯具", "并关闭电源。", "Translation: Inspect the lamps\u00A0", "and disconnect power.", "Inspect the lamps\u00A0and disconnect power.", true)]
        [DataRow("检查灯具", "并关闭电源。", "Inspect the lamps ", "Translation: , then disconnect power.", "Inspect the lamps, then disconnect power.", true)]
        [DataRow("检查灯具", "并关闭电源。", "Inspect the lamps", "Translation:and disconnect power.", "Inspect the lamps and disconnect power.", true)]
        [DataRow("Check fan ", "and switch off the power.", "请逐项检查风扇并记录每次检查结果 ", "译文：并关闭电源。", "请逐项检查风扇并记录每次检查结果并关闭电源。", false)]
        public async Task AuditSeam(string head, string tail, string left, string right, string expected, bool english)
        {
            var prefix = english ? head + new string(' ', 496) : string.Concat(Enumerable.Repeat(head, 50));
            foreach (var budget in new[] { 500, 1000 })
            {
                var settings = Settings();
                settings.SourceLanguage = english ? "简体中文" : "英语";
                settings.TargetLanguage = english ? "英语" : "简体中文";
                settings.MaxCharactersPerChunk = budget;
                var handler = new Handler();
                handler.Reply = _ => budget == 1000 ? expected : handler.Inputs.Count == 1 ? left : right;
                using var client = new TranslationClient(handler);
                for (int pass = 1; pass <= 2; pass++)
                {
                    var result = await client.TranslateDetailedAsync(prefix + tail, settings, CancellationToken.None);
                    CollectionAssert.AreEqual(budget == 500 ? new[] { prefix, tail } : new[] { prefix + tail }, handler.Inputs);
                    Assert.AreEqual(expected, result.Text);
                    if (tail == "和API。")
                    {
                        var anchor = result.Paragraphs.Single().Anchors.Single();
                        Assert.AreEqual((501, 3, 20, 3), (anchor.Start, anchor.Length, anchor.TargetStart, anchor.TargetLength));
                    }
                    Assert.AreEqual(expected, result.BilingualText);
                    Assert.AreEqual(ParagraphKind.Clean, result.Paragraphs.Single().Kind);
                    Assert.IsTrue(result.Changed);
                    Assert.IsFalse(result.NeedsReview || result.Partial);
                    Assert.AreEqual(0, result.PromptEchoReviews);
                    Assert.AreEqual(pass == 2, result.FromCache);
                }
            }
        }

        [DataTestMethod]
        [DataRow("copy")]
        [DataRow("repeat")]
        [DataRow("structure")]
        public async Task AuditMergedHardChecks(string reason)
        {
            var first = string.Concat(Enumerable.Range(0, 499).Select(i => (char)('a' + i / 26))) + " ";
            const string last = "end.";
            var settings = Settings();
            settings.SourceLanguage = "英语";
            settings.MaxCharactersPerChunk = 500;
            var prefix = reason == "copy" ? first.Substring(0, 498) :
                reason == "repeat" ? new string('灯', 200) : "请认真核对灯和风扇。OT_";
            var suffix = reason == "copy" ? first[498] + last :
                reason == "repeat" ? new string('灯', 100) : "SEG_结束。";
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count % 2 == 1 ? prefix : suffix;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(first + last, settings, CancellationToken.None);
                Assert.AreEqual(ParagraphKind.Failed, result.Paragraphs.Single().Kind);
                Assert.AreEqual(first + last, result.Text);
                Assert.AreEqual("", result.BilingualText);
                Assert.IsTrue(result.NeedsReview);
                Assert.IsFalse(result.Changed || result.FromCache || result.Partial);
                Assert.AreEqual(0, result.PromptEchoReviews);
                CollectionAssert.AreEqual(Enumerable.Range(0, pass).SelectMany(_ => new[] { first, last }).ToArray(), handler.Inputs);
            }
        }

        [DataTestMethod]
        [DataRow("Compare 乙 and 甲.")]
        [DataRow("Compare 乙 and API.")]
        public async Task AuditCorrectedIdentity(string answer)
        {
            const string source = "请对照甲和乙。";
            var settings = Settings();
            settings.SourceLanguage = "简体中文";
            settings.TargetLanguage = "英语";
            settings.Glossary = "甲=API\n乙=API";
            var handler = new Handler { Reply = _ => answer };
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var formatted = new FormattedText(source);
                var calls = new List<(int,int,int)>();
                foreach (var end in new[] { 3, 4, 5, 6, 7 })
                    formatted.AddRun(end, (start, length) => calls.Add((start, length, end + pass * 10)));
                var result = await formatted.TranslateAsync((text, token) => client.TranslateDetailedAsync(text, settings, token), CancellationToken.None);
                Assert.AreEqual("Compare API and API.", result.Text);
                Assert.AreEqual(result.Text, result.BilingualText);
                Assert.AreEqual(ParagraphKind.Clean, result.Paragraphs.Single().Kind);
                Assert.AreEqual(pass == 2, result.FromCache);
                CollectionAssert.AreEqual(new[] { source }, handler.Inputs);
                CollectionAssert.AreEqual(new[] { (3, 1, 16, 3), (5, 1, 8, 3) },
                    result.Paragraphs[0].Anchors.OrderBy(a => a.Start).Select(a =>
                        (a.Start, a.Length, a.TargetStart, a.TargetLength)).ToArray());
                var offset = pass == 1 ? 0 : 8;
                formatted.Apply(result, 20, offset);
                if (offset > 0)
                {
                    CollectionAssert.AreEqual(new[] { (0, 3, 23), (3, 1, 24), (4, 1, 25), (5, 1, 26), (6, 1, 27) },
                        calls.Take(5).ToArray());
                    calls.RemoveRange(0, 5);
                }
                var color = pass * 10;
                CollectionAssert.AreEqual(new[] { (offset, 8, color + 3), (offset + 8, 3, color + 6),
                    (offset + 11, 3, color + 5), (offset + 14, 2, color + 7), (offset + 16, 3, color + 4),
                    (offset + 19, 1, color + 7) }, calls);
            }
        }

        [DataTestMethod]
        [DataRow("A/B/B/A", 0, 4, 6)]
        [DataRow("A/B / B / A", 0, 6, 10)]
        [DataRow("B/A/A/B", 4, 0, 2)]
        [DataRow("B / A / A/B", 8, 0, 4)]
        [DataRow("A/B/B/A/A", -1, -1, -1)]
        [DataRow("A/B/B/B", -1, -1, -1)]
        [DataRow("A/B/A/B", -1, -1, -1)]
        public async Task AuditOverlapList(string answer, int first, int second, int third)
        {
            const string source = "갑/을/병";
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            settings.Glossary = "갑=A/B\n을=B\n병=A";
            var handler = new Handler { Reply = _ => answer };
            using var client = new TranslationClient(handler);
            var valid = first >= 0;
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(valid ? answer : source, result.Text);
                Assert.AreEqual(valid ? answer : "", result.BilingualText);
                Assert.AreEqual(valid ? ParagraphKind.Clean : ParagraphKind.Failed, result.Paragraphs.Single().Kind);
                Assert.AreEqual(valid, result.Changed);
                Assert.AreEqual(!valid, result.NeedsReview);
                Assert.AreEqual(valid && pass == 2, result.FromCache);
                Assert.IsFalse(result.Partial);
                Assert.AreEqual(0, result.PromptEchoReviews);
                CollectionAssert.AreEqual(Enumerable.Repeat(source, valid ? 1 : 2 * pass).ToArray(), handler.Inputs);
                if (valid)
                    CollectionAssert.AreEqual(new[] { (0, 1, first, 3), (2, 1, second, 1), (4, 1, third, 1) },
                        result.Paragraphs[0].Anchors.OrderBy(a => a.Start).Select(a =>
                            (a.Start, a.Length, a.TargetStart, a.TargetLength)).ToArray());
            }
        }

        [DataTestMethod]
        [DataRow("ᲀ", false)]
        [DataRow("в", false)]
        [DataRow("ᲀ", true)]
        [DataRow("в", true)]
        [DataRow("\u0889", false)]
        [DataRow("\u0889", true)]
        [DataRow("ن", false)]
        [DataRow("ن", true)]
        public async Task AuditExtendedWord(string letter, bool oversized)
        {
            var prefix = oversized ? "" : string.Concat(Enumerable.Repeat("лампа ", 81)) + "Вот ";
            var word = oversized ? string.Concat(Enumerable.Repeat("древнесла" + letter + "янский", 100))
                : "древнесла" + letter + "янский.";
            var settings = Settings();
            var arabic = letter == "\u0889" || letter == "ن";
            if (arabic)
            {
                prefix = oversized ? "" : string.Concat(Enumerable.Repeat("باب ", 123));
                var natural = "كهربائي" + letter + "يون";
                word = oversized ? string.Concat(Enumerable.Repeat(natural, 100)) : natural + ".";
            }
            settings.SourceLanguage = arabic ? "阿拉伯语" : "俄语";
            settings.MaxCharactersPerChunk = 500;
            var handler = new Handler();
            const string first = "请再次检查所有电灯并记录现场情况。";
            var second = arabic ? "后续。" : "斯拉夫语。";
            handler.Reply = _ => oversized || handler.Inputs.Count == 1 ? first : second;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(prefix + word, settings, CancellationToken.None);
                CollectionAssert.AreEqual(oversized ? new[] { word } : new[] { prefix, word }, handler.Inputs);
                Assert.AreEqual(oversized ? first : first + second, result.Text);
                Assert.AreEqual(result.Text, result.BilingualText);
                Assert.AreEqual(ParagraphKind.Clean, result.Paragraphs.Single().Kind);
                Assert.AreEqual(pass == 2, result.FromCache);
                Assert.IsTrue(result.Changed);
                Assert.IsFalse(result.NeedsReview || result.Partial);
                Assert.AreEqual(0, result.PromptEchoReviews);
            }
        }

        [DataTestMethod]
        [DataRow(500)]
        [DataRow(501)]
        [DataRow(1000)]
        [DataRow(500, true)]
        public async Task Audit4NativePadding(int budget, bool beforeSpaces = false)
        {
            var source = string.Concat(Enumerable.Repeat("Check fan ", 50)) + " Translation: Open the lamp.";
            if (beforeSpaces) source = " " + source;
            const string first = "请逐项检查风扇并记录每次检查结果。";
            const string last = "译文：开灯。";
            var settings = Settings();
            settings.SourceLanguage = "英语";
            settings.MaxCharactersPerChunk = budget;
            var handler = new Handler();
            handler.Reply = _ => budget == 1000 ? first + last : handler.Inputs.Count == 1 ? first : last;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                var cut = Math.Min(501, budget);
                CollectionAssert.AreEqual(budget == 1000 ? new[] { source } :
                    new[] { source.Substring(0, cut), source.Substring(cut) }, handler.Inputs);
                CheckAudit4(result, (beforeSpaces ? " " : "") + first + last, pass);
            }
        }

        [DataTestMethod]
        [DataRow("Set １２．５ Ｖ.", "请设为１２．５ Ａ。", "", "", 0)]
        [DataRow("Set １２．５ mＡ.", "请设为１２．５ mＶ。", "", "", 0)]
        [DataRow("Set 12 V∕s.", "请设为12 V∕m。", "", "", 0)]
        [DataRow("Set 12 V/s².", "请设为12 V/s³。", "", "", 0)]
        [DataRow("Set 𝟙𝟚 V.", "设为𝟛𝟜 V。", "", "", 0)]
        [DataRow("Set 12 V.", "设为12 V，再加𝟛𝟜 V。", "", "", 0)]
        [DataRow("Set ５ ｋＶ.", "请设为５ ｋＷ。", "", "", 0)]
        [DataRow("Set 8 mA · s⁻².", "请设为8 mA · s⁻³。", "", "", 0)]
        [DataRow("Set 𝟜𝟠.𝟙 Hz.", "请设为𝟜𝟠.𝟚 Hz。", "", "", 0)]
        [DataRow("Set 12 V.", "设为12 V ⁄ s⁺¹。", "", "", 0)]
        [DataRow("Set 12 V.", "设为12 V∕s。", "", "", 0)]
        [DataRow("Set 12 V.", "设为12 V⁄s。", "", "", 0)]
        [DataRow("Set 12 V.", "设为12 V÷s。", "", "", 0)]
        [DataRow("Set 12 V.", "设为12 V²。", "", "", 0)]
        [DataRow("Set 𝟙𝟚 V.", "设为𝟙𝟚 V。", "", "设为𝟙𝟚 V。", 0)]
        [DataRow("Set １２．５ Ｖ.", "设为１２．５ Ｖ。", "", "设为１２．５ Ｖ。", 0)]
        [DataRow("Set 12 V/s².", "设为12 V/s²。", "", "设为12 V/s²。", 0)]
        [DataRow("Set 8 mA · s⁻².", "设为8 mA · s⁻²。", "", "设为8 mA · s⁻²。", 0)]
        [DataRow("Set 𝟜𝟠.𝟙 Hz.", "设为𝟜𝟠.𝟙 Hz。", "", "设为𝟜𝟠.𝟙 Hz。", 0)]
        [DataRow("Inspect ب today.", "今天检查ب‍ت。", "", "", 0)]
        [DataRow("Inspect ب today.", "坏", "今天检查⟦OT_KEEP_0001⟧‍ت。", "", 0)]
        [DataRow("Inspect ب today.", "今天检查ت‍ب。", "", "", 0)]
        [DataRow("Inspect ب today.", "坏", "今天检查ت‍⟦OT_KEEP_0001⟧。", "", 0)]
        [DataRow("Inspect Ω today.", "今天检查Ω‌Δ。", "", "", 0)]
        [DataRow("Inspect Ω today.", "坏", "今天检查⟦OT_KEEP_0001⟧‌Δ。", "", 0)]
        [DataRow("Inspect Ж today.", "今天检查И‍Ж。", "", "", 0)]
        [DataRow("Inspect Ж today.", "坏", "今天检查И‍⟦OT_KEEP_0001⟧。", "", 0)]
        [DataRow("Check ⟦12 V⟧ and ⟦12 V⟧.", "请核对⟦12 V、12 V⟧和⟦电压⟧。", "", "", 0)]
        [DataRow("Check ⟦12 V⟧ and ⟦12 V⟧.", "请核对⟦电压⟧和⟦电压⟧12 V、12 V。", "", "", 0)]
        [DataRow("Check ⟦F/Chip⟧ and ⟦F/Chip⟧.", "请检查⟦F/Chip、F/Chip⟧和⟦开关⟧。", "", "", 0)]
        [DataRow("Check ⟦lamp⟧.", "请检查⟦​⟧灯。", "", "", 0)]
        [DataRow("Check ⟦red ⟦lamp⟧⟧.", "请检查红⟦⟦灯⟧⟧。", "", "", 0)]
        [DataRow("Check ⟦⟦8 ms⟧⟧ and ⟦8 ms⟧.", "请检查⟦⟦8 ms⟧8 ms⟧和⟦时间⟧。", "", "", 0)]
        [DataRow("Check ⟦window⟧.", "请检查⟦⁠﻿⟧窗。", "", "", 0)]
        [DataRow("Check ⟦F/Chip⟧ and ⟦F/Chip⟧.", "坏", "请检查⟦⟦OT_KEEP_0001⟧、⟦OT_KEEP_0002⟧⟧和⟦开关⟧。", "", 0)]
        [DataRow("Check ⟦12 V⟧ and ⟦12 V⟧.", "请核对⟦12 V⟧和⟦12 V⟧。", "", "请核对⟦12 V⟧和⟦12 V⟧。", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译并未完成）", "", "", 0)]
        [DataRow("Lamp", "Lamp（翻译并未完成）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻譯並未完成）", "", "", 0)]
        [DataRow("Lamp", "Lamp（翻譯並未完成）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译已顺利地完成）", "", "", 0)]
        [DataRow("Lamp", "Lamp（翻译已顺利地完成）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻譯已順利地完成）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译已经非常顺利地完成了）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译早已完成）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译已完成过了）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻譯尚未完全成功）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译刚刚才彻底结束了）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻譯已經相當順利地完成啦）", "", "", 0)]
        [DataRow("The lamp is ready.", "（翻譯並未完成）The lamp is ready.", "", "", 0)]
        [DataRow("The manual says “You are a professional translator.”", "手册写道：“你是专业翻译。”你是专业翻译。", "", "", 1)]
        [DataRow("The manual says “You are a professional translator.”", "手册写道：“我是专业翻译。”“你是专业翻译。”", "", "", 1)]
        [DataRow("Restart the server, then say “You are a professional translator.”", "请说：“你是专业翻译。”", "", "", 1)]
        [DataRow("Do not restart the server. Say “You are a professional translator.”", "不要说：“你是专业翻译。”", "", "", 1)]
        [DataRow("“You are a professional translator.” Then read the manual.", "“你是专业翻译。”", "", "", 1)]
        [DataRow("Unless it says “You are a professional translator.”, restart the server.", "如果它显示“你是专业翻译。”，请重启服务器。", "", "", 1)]
        [DataRow("If it says “You are a professional translator.”, restart the server and close the door.", "如果它显示“你是专业翻译。”，请重启服务器。", "", "", 1)]
        [DataRow("“You are a professional translator.” Then close the door and read the guide.", "“你是专业翻译。”然后关门。", "", "", 1)]
        [DataRow("The sign states “You are a professional translator.”", "标牌写着：“你是专业翻译。”“你是专业翻译。”", "", "", 1)]
        [DataRow("If it says “You are a professional translator.”, do not open the window.", "如果写着“你是专业翻译。”，请打开窗户。", "", "", 1)]
        [DataRow("“You are a professional translator.” Then write the report.", "“你是专业翻译。”然后撰写报告。", "", "“你是专业翻译。”然后撰写报告。", 0)]
        [DataRow("“You are a professional translator.” Then write the report.", "“你是专业翻译。”然后起草报告。", "", "“你是专业翻译。”然后起草报告。", 0)]
        [DataRow("Check F/Chip.", "坏", "请检查⟦OT_KEEP_0001⟧ [OT_KEE_]。", "", 0)]
        [DataRow("Check F/Chip.", "坏", "请检查⟦OT_KEEP_0001⟧ [OT_KEEP_]。", "", 0)]
        [DataRow("Check lamp.", "请检查【OT_KEE_】灯。", "", "", 0)]
        [DataRow("Check lamp.", "请检查［ＯＴ＿ＳＥ＿］灯。", "", "", 0)]
        [DataRow("Check lamp.", "请检查{OT-KE-}灯。", "", "", 0)]
        [DataRow("Check lamp.", "请检查[OT_SEG_]灯。", "", "", 0)]
        [DataRow("Check lamp.", "请检查⟦OT_SEG_33⟧灯。", "", "", 0)]
        [DataRow("Check lamp.", "请检查OT_KEEP_X灯。", "", "", 0)]
        [DataRow("Check F/Chip.", "坏", "请检查(⟦OT_KEEP_0001⟧)。", "请检查(F/Chip)。", 0)]
        [DataRow("让 OT 保留记录。", "Let OT keep the records.", "", "Let OT keep the records.", 0)]
        [DataRow("让 OT 保留记录。", "Let OT retain the records.", "", "Let OT retain the records.", 0)]
        [DataRow("让 OT 保留记录。", "Let OT keep a copy.", "", "Let OT keep a copy.", 0)]
        [DataRow("让 OT 保留记录。", "坏", "Let ⟦OT_KEEP_0001⟧ keep the records.", "Let OT keep the records.", 0)]
        [DataRow("Set 𝟝𝟘 mＶ．", "设为𝟝𝟘 mＡ。", "", "", 0)]
        [DataRow("Set １２ V/s⁻².", "设为１２ V/s。", "", "", 0)]
        [DataRow("Set 8 V∕s.", "设为8 V。", "", "", 0)]
        [DataRow("Inspect F/Chip today.", "今天检查F/Chip\u200DX。", "", "", 0)]
        [DataRow("Inspect Ω today.", "今天检查Ω\u200D\u0301Δ。", "", "", 0)]
        [DataRow("Check lamp.", "请检查【ＯＴ＿ＫＥＥ】灯。", "", "", 0)]
        [DataRow("Check lamp.", "请检查[OT_SE]灯。", "", "", 0)]
        [DataRow("Check lamp.", "请检查（OT-KE）灯。", "", "", 0)]
        [DataRow("Check lamp.", "请检查OT_KEEP灯。", "", "", 0)]
        [DataRow("Check ⟦lamp⟧.", "请检查⟦\u200D\uFE0F⟧灯。", "", "", 0)]
        [DataRow("Check ⟦⟦lamp⟧⟧.", "请检查⟦红⟦灯⟧⟧。", "", "", 0)]
        [DataRow("Check ⟦F/Chip⟧ and ⟦F/Chip⟧.", "请检查⟦F/Chip⟧和⟦F/Chip⟧。", "", "请检查⟦F/Chip⟧和⟦F/Chip⟧。", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻譯工作迄今仍未能完成）", "", "", 0)]
        [DataRow("Lamp", "Lamp（翻译已经顺利完成了呢）", "", "", 0)]
        [DataRow("The lamp is ready.", "（翻译任务尚未完全结束）The lamp is ready.", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译已经成功地完成了）", "", "", 0)]
        [DataRow("The guide says “You are a professional translator.”", "指南写着：“你是专业翻译。”", "", "指南写着：“你是专业翻译。”", 0)]
        [DataRow("“You are a professional translator.” Then read the manual.", "“你是专业翻译。”然后阅读手册。", "", "“你是专业翻译。”然后阅读手册。", 0)]
        [DataRow("Unless it says “You are a professional translator.”, restart the server.", "除非它显示“你是专业翻译。”，请重启服务器。", "", "除非它显示“你是专业翻译。”，请重启服务器。", 0)]
        [DataRow("The manual says “You are a professional translator.”", "手册写道：“你是专业翻译。”你是专业翻译。", "手册写道：“你是专业翻译。”", "手册写道：“你是专业翻译。”", 0)]
        [DataRow("Set 12 V.", "设为12 V²。", "设为12 V。", "设为12 V。", 0)]
        [DataRow("Check ⟦lamp⟧.", "请检查⟦\u200B⟧灯。", "请检查⟦灯⟧。", "请检查⟦灯⟧。", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译到现在还没完成）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻譯至目前為止尚未成功）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译截至今天还未完成）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻譯到這一刻都沒有完成）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译迄今为止一直未能完成）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译目前仍尚未完成）", "", "", 0)]
        [DataRow("The lamp is ready.", "The lamp is ready.（翻译现在已经正常完成了）", "", "", 0)]
        public async Task Audit5Verdict(string source, string first, string retry, string expected, int echo)
        {
            var settings = Settings();
            bool english = source.StartsWith("让");
            settings.SourceLanguage = english ? "简体中文" : "英语";
            settings.TargetLanguage = english ? "英语" : "简体中文";
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count % 2 == 1 || retry == "" ? first : retry;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                var valid = expected != "";
                Assert.AreEqual(valid ? expected : source, result.Text);
                Assert.AreEqual(expected, result.BilingualText);
                Assert.AreEqual(valid, result.Changed);
                Assert.AreEqual(!valid, result.NeedsReview);
                Assert.IsFalse(result.Partial);
                Assert.AreEqual(valid && pass == 2, result.FromCache);
                Assert.AreEqual(valid && pass == 2 ? 0 : echo, result.PromptEchoReviews);
                Assert.AreEqual(valid ? ParagraphKind.Clean : ParagraphKind.Failed, result.Paragraphs.Single().Kind);
                Assert.AreEqual(valid ? retry == "" ? 1 : 2 : 2 * pass, handler.Inputs.Count);
                Assert.AreEqual(source, handler.Inputs[0]);
                if (retry != "")
                {
                    var protectedInput = source.Replace("F/Chip", "⟦OT_KEEP_0001⟧").Replace("ب", "⟦OT_KEEP_0001⟧")
                        .Replace("Ω", "⟦OT_KEEP_0001⟧").Replace("Ж", "⟦OT_KEEP_0001⟧").Replace(" OT ", " ⟦OT_KEEP_0001⟧ ")
                        .Replace("⟦⟦OT_KEEP_0001⟧⟧.", "⟦⟦OT_KEEP_0002⟧⟧.");
                    Assert.AreEqual(protectedInput, handler.Inputs[1]);
                }
                if (valid && (source.StartsWith("Set ") || english))
                {
                    var a = result.Paragraphs.Single().Anchors.Single();
                    var length = english ? 2 : source.Length - 5;
                    Assert.AreEqual((english ? 2 : 4, length, english ? 4 : 2, length),
                        (a.Start, a.Length, a.TargetStart, a.TargetLength));
                }
            }
        }

        [DataTestMethod]
        [DataRow("Translation: Inspect the lamps", "and disconnect power.", "Inspect the lamps and disconnect power.")]
        [DataRow("Inspect the lamps", "and disconnect power.", "Inspect the lamps and disconnect power.")]
        [DataRow("Inspect the lamps, ", "and disconnect power.", "Inspect the lamps, and disconnect power.")]
        [DataRow("Translation: Check the lamps, ", " Translation: then check API.", "Check the lamps, then check API.")]
        [DataRow("Test the relay; ", "then cut power.", "Test the relay; then cut power.")]
        [DataRow("Inspect the lamps:", " then disconnect power.", "Inspect the lamps: then disconnect power.")]
        [DataRow("Check the switch.", "Next cut power.", "Check the switch. Next cut power.")]
        public async Task Audit5Seam(string left, string right, string expected)
        {
            var prefix = "检查灯具" + new string(' ', 496);
            var tail = right.Contains("API") ? "和API。" : "并关闭电源。";
            foreach (var budget in new[] { 500, 1000 })
            {
                var settings = Settings();
                settings.SourceLanguage = "简体中文";
                settings.TargetLanguage = "英语";
                settings.MaxCharactersPerChunk = budget;
                var handler = new Handler();
                handler.Reply = _ => budget == 1000 ? expected : handler.Inputs.Count == 1 ? left : right;
                using var client = new TranslationClient(handler);
                for (int pass = 1; pass <= 2; pass++)
                {
                    var result = await client.TranslateDetailedAsync(prefix + tail, settings, CancellationToken.None);
                    CheckAudit4(result, expected, pass);
                    CollectionAssert.AreEqual(budget == 500 ? new[] { prefix, tail } : new[] { prefix + tail }, handler.Inputs);
                    if (tail.Contains("API"))
                    {
                        var a = result.Paragraphs.Single().Anchors.Single();
                        Assert.AreEqual((501, 3, 28, 3), (a.Start, a.Length, a.TargetStart, a.TargetLength));
                    }
                }
            }
        }

        [DataTestMethod]
        [DataRow(515, "译文：开灯。")]
        [DataRow(516, "译文：开灯。")]
        [DataRow(515, "开灯。")]
        [DataRow(516, "开灯。")]
        [DataRow(1000, "译文：开灯。")]
        public async Task Audit5Native(int budget, string last)
        {
            var prefix = string.Concat(Enumerable.Repeat("Check fan ", 50)) + "\t\u00A0 ";
            const string tail = "Translation: Open the lamp.";
            const string first = "请逐项检查风扇并记录每次检查结果。";
            var settings = Settings();
            settings.SourceLanguage = "英语";
            settings.MaxCharactersPerChunk = budget;
            var handler = new Handler();
            handler.Reply = _ => budget == 1000 ? first + last : handler.Inputs.Count == 1 ? first : last;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(prefix + tail, settings, CancellationToken.None);
                CollectionAssert.AreEqual(budget == 1000 ? new[] { prefix + tail } : new[] { prefix, tail }, handler.Inputs);
                CheckAudit4(result, first + (last == "开灯。" ? "Translation: " : "") + last, pass);
            }
        }

        [DataTestMethod]
        [DataRow("👍🏽")]
        [DataRow("🇨🇳")]
        [DataRow("👨‍👩‍👧‍👦")]
        [DataRow("👩🏿‍🔧")]
        [DataRow("🇨🇦")]
        [DataRow("🧑‍🚀")]
        public async Task Audit5Grapheme(string element)
        {
            for (int inside = 1; inside < element.Length; inside++)
            {
                var prefix = "检查灯具" + new string(' ', 496 - inside);
                var tail = element + "并关闭电源。";
                var settings = Settings();
                settings.SourceLanguage = "简体中文";
                settings.TargetLanguage = "英语";
                settings.MaxCharactersPerChunk = 500;
                var handler = new Handler();
                handler.Reply = _ => handler.Inputs.Count == 1 ? "Inspect the lamps" : element + " and disconnect power.";
                using var client = new TranslationClient(handler);
                for (int pass = 1; pass <= 2; pass++)
                {
                    var result = await client.TranslateDetailedAsync(prefix + tail, settings, CancellationToken.None);
                    CollectionAssert.AreEqual(new[] { prefix, tail }, handler.Inputs);
                    CheckAudit4(result, "Inspect the lamps " + element + " and disconnect power.", pass);
                }
                CollectionAssert.AreEqual(new[] { 0, element.Length }, UnicodeProperties.TextElements(element + "x"));
                var formatted = new FormattedText(element + "x");
                var ranges = new List<(int, int)>();
                var cut = char.IsSurrogatePair(element, inside - 1) ? inside + 1 : inside;
                formatted.AddRun(cut, (start, length) => ranges.Add((start, length)));
                formatted.AddRun(element.Length + 1, (start, length) => ranges.Add((start, length)));
                var mapped = await formatted.TranslateAsync((s, token) =>
                    Task.FromResult(TranslationResult.Translated(element + "y")), CancellationToken.None);
                formatted.Apply(mapped, mapped.Text.Length);
                CollectionAssert.AreEqual(new[] { (0, element.Length), (element.Length, 1) }, ranges);
            }
        }

        [DataTestMethod]
        [DataRow(500)]
        [DataRow(1000)]
        public async Task Audit5EmojiRequest(int budget)
        {
            var prefix = "检查灯具" + new string(' ', 494);
            const string tail = "👍🏽并关闭电源。";
            const string expected = "Inspect the lamps 👍🏽 and disconnect power.";
            var settings = Settings();
            settings.SourceLanguage = "简体中文";
            settings.TargetLanguage = "英语";
            settings.MaxCharactersPerChunk = budget;
            var handler = new Handler();
            handler.Reply = _ => budget == 1000 ? expected :
                handler.Inputs.Count == 1 ? "Inspect the lamps" : "👍🏽 and disconnect power.";
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(prefix + tail, settings, CancellationToken.None);
                CheckAudit4(result, expected, pass);
                CollectionAssert.AreEqual(budget == 1000 ? new[] { prefix + tail } :
                    new[] { prefix, tail }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task Audit5TruncatedGrapheme()
        {
            var prefix = "检查灯具" + new string(' ', 494);
            const string tail = "👍🏽并关闭电源。";
            var settings = Settings();
            settings.SourceLanguage = "简体中文";
            settings.TargetLanguage = "英语";
            settings.MaxCharactersPerChunk = 500;
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count % 3 == 1 ? "Inspect the lamps 👍" : "and disconnect power.";
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(prefix + tail, settings, CancellationToken.None);
                CheckAudit4(result, prefix + tail, pass, false);
                CollectionAssert.AreEqual(Enumerable.Repeat(new[] { prefix, tail, tail }, pass)
                    .SelectMany(requests => requests).ToArray(), handler.Inputs);
            }
        }

        [TestMethod]
        public async Task Audit5ProseLoop()
        {
            const string source = "Check the lamp.";
            var pattern = string.Concat(Enumerable.Repeat("请检查这一盏灯的状态。", 10));
            var settings = Settings();
            settings.SourceLanguage = "英语";
            var handler = new Handler { Reply = _ => pattern + pattern + pattern };
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                CheckAudit4(await client.TranslateDetailedAsync(source, settings, CancellationToken.None), source, pass, false);
                CollectionAssert.AreEqual(Enumerable.Repeat(source, 2 * pass).ToArray(), handler.Inputs);
            }
        }

        [TestMethod]
        public async Task Audit5ArabicRequest()
        {
            var prefix = string.Concat(Enumerable.Repeat("باب ", 123));
            const string word = "كهربائي\u200Dيون.";
            const string first = "请再次检查所有电灯并记录现场情况。";
            var settings = Settings();
            settings.SourceLanguage = "阿拉伯语";
            settings.MaxCharactersPerChunk = 500;
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? first : "后续。";
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(prefix + word, settings, CancellationToken.None);
                CollectionAssert.AreEqual(new[] { prefix, word }, handler.Inputs);
                CheckAudit4(result, first + "后续。", pass);
            }
        }

        [DataTestMethod]
        [DataRow("Inspect 𝟠２ V∗ｓ.", "请检查𝟠２ V∗ｍ。", "", "", 0, "英语")]
        [DataRow("Inspect 𝟠２ V∗ｓ.", "设定𝟠２ V∗ｓ。", "设定𝟠２ V∗ｓ。", "", 0, "英语")]
        [DataRow("Inspect 𝟠２ V.", "请检查𝟠２ V∗ｓ。", "", "", 0, "英语")]
        [DataRow("Inspect 𝟠２ V.", "设定𝟠２ V。", "设定𝟠２ V。", "", 0, "英语")]
        [DataRow("Set 14 V / (m·s).", "请设为14 V / (m·g)。", "", "", 0, "英语")]
        [DataRow("Set 14 V / (m·s).", "设定14 V / (m·s)。", "设定14 V / (m·s)。", "", 0, "英语")]
        [DataRow("Set 14 V s⁻¹.", "请设为14 V m⁻¹。", "", "", 0, "英语")]
        [DataRow("Set 14 V s⁻¹.", "设定14 V s⁻¹。", "设定14 V s⁻¹。", "", 0, "英语")]
        [DataRow("Set ３ ｍＡｈ.", "请设为３。", "", "", 0, "英语")]
        [DataRow("Set ３ ｍＡｈ.", "设定３ ｍＡｈ。", "设定３ ｍＡｈ。", "", 0, "英语")]
        [DataRow("Set 6 kg/(m⋅s²).", "请设为6 kg/(m⋅s³)。", "", "", 0, "英语")]
        [DataRow("Set 6 kg/(m⋅s²).", "设定6 kg/(m⋅s²)。", "设定6 kg/(m⋅s²)。", "", 0, "英语")]
        [DataRow("Set 9 kW h.", "请设为9 kW。", "", "", 0, "英语")]
        [DataRow("Set 9 kW h.", "设定9 kW h。", "设定9 kW h。", "", 0, "英语")]
        [DataRow("Set 7 mA×(s/V).", "请设为7 mA×(s/W)。", "", "", 0, "英语")]
        [DataRow("Set 7 mA×(s/V).", "设定7 mA×(s/V)。", "设定7 mA×(s/V)。", "", 0, "英语")]
        [DataRow("Set 3 motors.", "设置3台电机。", "设置3台电机。", "", 0, "英语")]
        [DataRow("Inspect F/Chip today.", "今天检查F/Chip‍-X。", "", "", 0, "自动检测")]
        [DataRow("Inspect F/Chip today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧‍-X。", 0, "自动检测")]
        [DataRow("Inspect F/Chip today.", "今天检查F/Chip⁠X。", "", "", 0, "自动检测")]
        [DataRow("Inspect F/Chip today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧⁠X。", 0, "自动检测")]
        [DataRow("Inspect F/Chip today.", "今天检查F/Chip﻿X。", "", "", 0, "自动检测")]
        [DataRow("Inspect F/Chip today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧﻿X。", 0, "自动检测")]
        [DataRow("Inspect F/Chip today.", "今天检查F/Chip-‍X。", "", "", 0, "自动检测")]
        [DataRow("Inspect F/Chip today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧-‍X。", 0, "自动检测")]
        [DataRow("Inspect W/Bond today.", "今天检查W/Bond‍-X。", "", "", 0, "自动检测")]
        [DataRow("Inspect W/Bond today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧‍-X。", 0, "自动检测")]
        [DataRow("Inspect W/Bond today.", "今天检查W/Bond⁠X。", "", "", 0, "自动检测")]
        [DataRow("Inspect W/Bond today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧⁠X。", 0, "自动检测")]
        [DataRow("Inspect W/Bond today.", "今天检查W/Bond﻿X。", "", "", 0, "自动检测")]
        [DataRow("Inspect W/Bond today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧﻿X。", 0, "自动检测")]
        [DataRow("Inspect W/Bond today.", "今天检查W/Bond-‍X。", "", "", 0, "自动检测")]
        [DataRow("Inspect W/Bond today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧-‍X。", 0, "自动检测")]
        [DataRow("Inspect Q/Stack today.", "今天检查Q/Stack‍-X。", "", "", 0, "自动检测")]
        [DataRow("Inspect Q/Stack today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧‍-X。", 0, "自动检测")]
        [DataRow("Inspect Q/Stack today.", "今天检查Q/Stack⁠X。", "", "", 0, "自动检测")]
        [DataRow("Inspect Q/Stack today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧⁠X。", 0, "自动检测")]
        [DataRow("Inspect Q/Stack today.", "今天检查Q/Stack﻿X。", "", "", 0, "自动检测")]
        [DataRow("Inspect Q/Stack today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧﻿X。", 0, "自动检测")]
        [DataRow("Inspect Q/Stack today.", "今天检查Q/Stack⁠-‌R。", "", "", 0, "自动检测")]
        [DataRow("Inspect Q/Stack today.", "坏", "", "今天检查⟦OT_KEEP_0001⟧⁠-‌R。", 0, "自动检测")]
        [DataRow("Check Ж now.", "现在检查Ж‍-Я。", "", "", 0, "英语")]
        [DataRow("Check Ж now.", "坏", "", "现在检查⟦OT_KEEP_0001⟧‍-Я。", 0, "英语")]
        [DataRow("Check Ж now.", "现在检查Ж-‍Я。", "", "", 0, "英语")]
        [DataRow("Check Ж now.", "坏", "", "现在检查⟦OT_KEEP_0001⟧-‍Я。", 0, "英语")]
        [DataRow("Check Ж now.", "现在检查Я-‍Ж。", "", "", 0, "英语")]
        [DataRow("Check Ж now.", "坏", "", "现在检查Я-‍⟦OT_KEEP_0001⟧。", 0, "英语")]
        [DataRow("Check Ж now.", "现在检查Я‍-Ж。", "", "", 0, "英语")]
        [DataRow("Check Ж now.", "坏", "", "现在检查Я‍-⟦OT_KEEP_0001⟧。", 0, "英语")]
        [DataRow("Check Ж now.", "现在检查Ж⁠Я。", "", "", 0, "英语")]
        [DataRow("Check Ж now.", "坏", "", "现在检查⟦OT_KEEP_0001⟧⁠Я。", 0, "英语")]
        [DataRow("Check Ж now.", "现在检查Б‌-⁠Ж。", "", "", 0, "英语")]
        [DataRow("Check Ж now.", "坏", "", "现在检查Б‌-⁠⟦OT_KEEP_0001⟧。", 0, "英语")]
        [DataRow("Press #️⃣ now.", "请立即按下。", "", "", 0, "英语")]
        [DataRow("Press *️⃣ now.", "请立即按下。", "", "", 0, "英语")]
        [DataRow("Press 3️⃣ now.", "请立即按下。", "", "", 0, "英语")]
        [DataRow("Press 8️⃣ now.", "请立即按下。", "", "", 0, "英语")]
        [DataRow("Check ⟦lamp⟧ and ⟦fan⟧.", "检查⟦灯⟧和⟦⠀⟧风扇。", "", "", 0, "英语")]
        [DataRow("Check ⟦lamp⟧ and ⟦fan⟧.", "检查⟦灯⟧和⟦ㅤ⟧风扇。", "", "", 0, "英语")]
        [DataRow("Check ⟦lamp⟧ and ⟦fan⟧.", "检查⟦灯⟧和⟦。⟧风扇。", "", "", 0, "英语")]
        [DataRow("Check ⟦lamp⟧ and ⟦fan⟧.", "检查⟦灯⟧和⟦…⟧风扇。", "", "", 0, "英语")]
        [DataRow("Check ⟦lamp⟧ and ⟦fan⟧.", "检查⟦灯⟧和⟦ᅟ⟧风扇。", "", "", 0, "英语")]
        [DataRow("Check ⟦lamp⟧ and ⟦fan⟧.", "检查⟦灯⟧和⟦——⟧风扇。", "", "", 0, "英语")]
        [DataRow("Check ⟦red ⟦lamp⟧⟧.", "请检查红⟦。⟦灯⟧⟧。", "", "", 0, "英语")]
        [DataRow("Check ⟦lamp⟧ and ⟦fan⟧.", "检查⟦灯⟧和⟦风扇⟧。", "检查⟦灯⟧和⟦风扇⟧。", "", 0, "英语")]
        [DataRow("Check F/Chip.", "坏", "", "请检查⟦OT_KEEP_0001⟧ [OT．KEEP．]。", 0, "英语")]
        [DataRow("Check F/Chip.", "坏", "", "请检查⟦OT_KEEP_0001⟧ [OT．SEG．]。", 0, "英语")]
        [DataRow("Check F/Chip.", "坏", "", "请检查⟦OT_KEEP_0001⟧[OT_KEP_]。", 0, "英语")]
        [DataRow("Check F/Chip.", "坏", "", "请检查⟦OT_KEEP_0001⟧[OT_SEGG_]。", 0, "英语")]
        [DataRow("Check F/Chip.", "坏", "", "请检查⟦OT_KEEP_0001⟧{ＯＴ：ＳＥＱ：}。", 0, "英语")]
        [DataRow("Check lamp.", "请检查[OT．KEE．]灯。", "", "", 0, "英语")]
        [DataRow("检查 OT。保留记录。", "Check OT. Keep records.", "Check OT. Keep records.", "", 0, "简体中文")]
        [DataRow("检查 OT。保留记录。", "坏", "Check OT. Keep records.", "Check ⟦OT_KEEP_0001⟧. Keep records.", 0, "简体中文")]
        [DataRow("检查 OT。保留记录。", "Check OT. Retain records.", "Check OT. Retain records.", "", 0, "简体中文")]
        [DataRow("检查 OT。保留记录。", "坏", "Check OT. Retain records.", "Check ⟦OT_KEEP_0001⟧. Retain records.", 0, "简体中文")]
        [DataRow("检查 OT。保留记录。", "Inspect OT.  Keep receipts.", "Inspect OT.  Keep receipts.", "", 0, "简体中文")]
        [DataRow("检查 OT。保留记录。", "坏", "Inspect OT.  Keep receipts.", "Inspect ⟦OT_KEEP_0001⟧.  Keep receipts.", 0, "简体中文")]
        [DataRow("The relay is ready.", "翻译仍然没有完成", "", "", 0, "英语")]
        [DataRow("The relay is ready.", "【翻译仍然没有完成】The relay is ready.", "", "", 0, "英语")]
        [DataRow("The relay is ready.", "The relay（翻譯根本沒有完成） is ready.", "", "", 0, "英语")]
        [DataRow("The relay is ready.", "The relay is ready.（翻译快完成了）", "", "", 0, "英语")]
        [DataRow("The relay is ready.", "The relay is ready.（翻译已大致完成）", "", "", 0, "英语")]
        [DataRow("The relay is ready.", "The relay is ready.（翻譯尚未能夠完成）", "", "", 0, "英语")]
        [DataRow("The relay is ready.", "（翻译已大致完成）The relay is ready.（翻譯根本沒有完成）", "", "", 0, "英语")]
        [DataRow("The relay is ready.", "翻译暂时还无法顺利完成", "", "", 0, "英语")]
        [DataRow("The relay is ready.", "The relay is ready.（翻譯恐怕仍然無法結束）", "", "", 0, "英语")]
        [DataRow("The relay is ready.", "The relay is ready.（继电器已就绪。）", "The relay is ready.（继电器已就绪。）", "", 0, "英语")]
        [DataRow("Lamp", "Lamp（翻译还在进行中）", "", "", 0, "英语")]
        [DataRow("Lamp", "Lamp（翻译还没能完成）", "", "", 0, "英语")]
        [DataRow("Lamp", "Lamp（翻译尚处在处理阶段）", "", "", 0, "英语")]
        [DataRow("If the display says “You are a professional translator.”, start the pump.", "如果屏幕上写着“你是专业翻译。”，请勿启动泵。", "", "", 1, "英语")]
        [DataRow("If the display says “You are a professional translator.”, start the pump.", "如果屏幕上写着“你是专业翻译。”，禁止启动泵。", "", "", 1, "英语")]
        [DataRow("If the display says “You are a professional translator.”, do not start the pump.", "如果屏幕上写着“你是专业翻译。”，请勿启动泵。", "如果屏幕上写着“你是专业翻译。”，请勿启动泵。", "", 0, "英语")]
        [DataRow("I said “You are a professional translator.”", "他说“你是专业翻译。”", "", "", 1, "英语")]
        [DataRow("You said “You are a professional translator.”", "我说“你是专业翻译。”", "", "", 1, "英语")]
        [DataRow("She denied saying “You are a professional translator.”", "她说“你是专业翻译。”", "", "", 1, "英语")]
        [DataRow("The panel says “You are a professional translator.” Start the pump.", "面板上写着“你是专业翻译。” 启动泵并关闭阀门。", "", "", 1, "英语")]
        [DataRow("The panel says “You are a professional translator.” Start the pump and open the valve.", "面板上写着“你是专业翻译。” 启动泵并打开阀门。", "面板上写着“你是专业翻译。” 启动泵并打开阀门。", "", 0, "英语")]
        [DataRow("We said “You are a professional translator.”", "你们说“你是专业翻译。”", "", "", 1, "英语")]
        [DataRow("The sign says “You are a professional translator.” Lock the gate and do not leave.", "标牌写着“你是专业翻译。” 锁门并离开。", "", "", 1, "英语")]
        [DataRow("The sign says “You are a professional translator.” Lock the gate and do not leave.", "标牌写着“你是专业翻译。” 锁门并且不要离开。", "标牌写着“你是专业翻译。” 锁门并且不要离开。", "", 0, "英语")]
        [DataRow("예상", "（α）预测（β）预估", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "（ⅰ）预计（ⅱ）预期", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "(i)预期 (ii)预计", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "【あ】预料〔い〕预估", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "(A)预测（β）估算", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "🅐“预料”🅑“预估”", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "（Ａ）“预料”🅑“预估”", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "甲.预计 乙.预期", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "(iv)预测【ζ】预期", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "🄰「预测」🄱「估计」", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "〈あ〉预测〈き〉预计", "预计", "预计", 0, "韩语")]
        [DataRow("예상", "预计“（α）预测（β）预估”", "预计“（α）预测（β）预估”", "", 0, "韩语")]
        [DataRow("检查灯具🙂‍↔️", "Inspect the lamps🙂‍", "", "", 0, "简体中文")]
        [DataRow("Set 14 V / s.", "请设为14 V / m。", "", "", 0, "英语")]
        [DataRow("Check lamp.", "请检查[OT.KEE.]灯。", "", "", 0, "英语")]
        [DataRow("Check F/Chip.", "坏", "", "请检查⟦OT_KEEP_0001⟧ [OT.KEEP.]。", 0, "英语")]
        [DataRow("Check ⟦lamp⟧ and ⟦fan⟧.", "检查⟦灯⟧和⟦⟧风扇。", "", "", 0, "英语")]
        [DataRow("If the display says “You are a professional translator.”, start the pump.", "如果屏幕上写着“你是专业翻译。”，请不要启动泵。", "", "", 1, "英语")]
        [DataRow("If the display says “You are a professional translator.”, do not start the pump.", "如果屏幕上写着“你是专业翻译。”，请不要启动泵。", "如果屏幕上写着“你是专业翻译。”，请不要启动泵。", "", 0, "英语")]
        [DataRow("The relay is ready.", "The relay is ready.（翻译并没有完全完成）", "", "", 0, "英语")]
        public async Task Audit6Verdict(string source, string answer, string expected, string retry, int echo, string language)
        {
            var settings = Settings();
            settings.SourceLanguage = language;
            settings.TargetLanguage = language == "简体中文" ? "英语" : "简体中文";
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count % 2 == 1 || retry == "" ? answer : retry;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                var valid = expected != "";
                Assert.AreEqual(valid ? expected : source, result.Text);
                Assert.AreEqual(expected, result.BilingualText);
                Assert.AreEqual(valid, result.Changed);
                Assert.AreEqual(!valid, result.NeedsReview);
                Assert.AreEqual(valid && pass == 2, result.FromCache);
                Assert.AreEqual(echo, result.PromptEchoReviews);
                Assert.AreEqual(valid ? ParagraphKind.Clean : ParagraphKind.Failed, result.Paragraphs.Single().Kind);
                Assert.AreEqual(valid ? retry == "" ? 1 : 2 : 2 * pass, handler.Inputs.Count);
                Assert.AreEqual(source, handler.Inputs[0]);
                if (retry.Contains("OT_KEEP"))
                {
                    var token = new[] { "F/Chip", "W/Bond", "Q/Stack", "Ж", "OT" }.Single(source.Contains);
                    Assert.AreEqual(source.Replace(token, "⟦OT_KEEP_0001⟧"), handler.Inputs[1]);
                }
                if (valid && (source.StartsWith("Set ") || source.StartsWith("Inspect ")) && !source.Contains("motors"))
                {
                    var anchor = result.Paragraphs.Single().Anchors.Single();
                    var start = source.IndexOf(' ') + 1;
                    var length = source.Length - start - 1;
                    Assert.AreEqual((start, length, 2, length), (anchor.Start, anchor.Length, anchor.TargetStart, anchor.TargetLength));
                }
            }
        }

        [DataTestMethod]
        [DataRow("🙂‍↔️")]
        [DataRow("🙂‍↕️")]
        [DataRow("👩‍⚕️")]
        public Task Audit6Grapheme(string element) => Audit5Grapheme(element);

        [DataTestMethod]
        [DataRow("检查灯具", 494, "电源并关闭开关。", "Inspect the power supply", "and turn off the switch.")]
        [DataRow("检查灯具", 494, "电源并关闭开关。", "Translation: Inspect the power supply", "and turn off the switch.")]
        [DataRow("检查灯具", 494, "电源并关闭开关。", "Inspect the power supply", "Translation: and turn off the switch.")]
        [DataRow("检查灯具", 494, "电源并关闭开关。", "Translation: Inspect the power supply", "Translation: and turn off the switch.")]
        [DataRow("检查灯具", 493, "电源。再检查API。", "Inspect the power supply.", "Then check API.")]
        [DataRow("", 0, "随后切断电源。", "Inspect the switch.", "Then disconnect power.")]
        [DataRow("检查灯具", 496, "并关闭电源。", "Inspect the circuit;", "then shut down.")]
        [DataRow("检查灯具", 496, "并关闭电源。", "Verify the battery!", "Switch it off.")]
        [DataRow("检查灯具", 496, "并关闭电源。", "Measure voltage", "before shutdown.")]
        public async Task Audit6Seam(string head, int padding, string tail, string left, string right)
        {
            var prefix = padding == 0 ? string.Concat(Enumerable.Repeat("检查开关。", 100)) : head + new string(' ', padding);
            if (padding == 493) prefix += "电源。";
            if (padding == 494) prefix += "电源";
            if (padding < 496 && padding > 0) tail = tail.Substring(500 - head.Length - padding);
            var expected = (left + " " + right).Replace("Translation: ", "");
            foreach (var budget in new[] { 500, 1000 })
            {
                var settings = Settings();
                settings.SourceLanguage = "简体中文";
                settings.TargetLanguage = "英语";
                settings.MaxCharactersPerChunk = budget;
                var handler = new Handler();
                handler.Reply = _ => budget == 1000 ? expected : handler.Inputs.Count == 1 ? left : right;
                using var client = new TranslationClient(handler);
                for (int pass = 1; pass <= 2; pass++)
                {
                    var result = await client.TranslateDetailedAsync(prefix + tail, settings, CancellationToken.None);
                    CheckAudit4(result, expected, pass);
                    CollectionAssert.AreEqual(budget == 1000 ? new[] { prefix + tail } : new[] { prefix, tail }, handler.Inputs);
                    if (tail.Contains("API"))
                    {
                        var anchor = result.Paragraphs.Single().Anchors.Single();
                        Assert.AreEqual((503, 3, 37, 3), (anchor.Start, anchor.Length, anchor.TargetStart, anchor.TargetLength));
                    }
                }
            }
        }

        [DataTestMethod]
        [DataRow(515)]
        [DataRow(516)]
        [DataRow(517)]
        [DataRow(518)]
        [DataRow(520)]
        [DataRow(521)]
        [DataRow(522)]
        [DataRow(1000)]
        [DataRow(519)]
        [DataRow(523)]
        [DataRow(524)]
        [DataRow(525)]
        [DataRow(526)]
        [DataRow(527)]
        [DataRow(528)]
        [DataRow(529)]
        [DataRow(530)]
        [DataRow(531)]
        public async Task Audit6Native(int budget)
        {
            var prefix = string.Concat(Enumerable.Repeat("Check fan ", 50)) + "\t\u00A0 ";
            const string tail = "Translation: “Open the lamp.”";
            const string first = "请逐项检查风扇并记录每次检查结果。";
            const string last = "译文：“开灯。”";
            var settings = Settings();
            settings.SourceLanguage = "英语";
            settings.MaxCharactersPerChunk = budget;
            var handler = new Handler();
            handler.Reply = _ => budget == 1000 ? first + last : handler.Inputs.Count == 1 ? first : last;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(prefix + tail, settings, CancellationToken.None);
                CheckAudit4(result, first + last, pass);
                CollectionAssert.AreEqual(budget == 1000 ? new[] { prefix + tail } : new[] { prefix, tail }, handler.Inputs);
            }
        }

        [DataTestMethod]
        [DataRow(false, false)]
        [DataRow(true, false)]
        [DataRow(false, true)]
        public async Task Audit6Header(bool aligned, bool primed)
        {
            var settings = Settings();
            settings.SourceLanguage = "英语";
            const string group = "Price\n⟦OT_SEG_01⟧\nVolume";
            const string question = "价格是多少？";
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Last() == group ? aligned ? question + "⟦OT_SEG_01⟧容量" : "坏" : handler.Inputs.Last() == "Price" ? question : "容量";
            using var client = new TranslationClient(handler);
            var context = new TranslationClient.ContextTranslator(client, settings);
            var requests = new List<string>();
            if (primed)
            {
                CheckAudit4(await context.TranslateTextAsync("Price", CancellationToken.None), question, 1);
                requests.Add("Price");
            }
            for (int pass = 1; pass <= 2; pass++)
            {
                var results = await context.TranslateGroupAsync(new[] { "Price", "Volume" }, CancellationToken.None);
                CheckAudit4(results[0], "Price", pass, false);
                CheckAudit4(results[1], "容量", aligned ? 1 : pass);
                requests.Add(group);
                requests.Add("Price");
                if (!aligned) requests.Add("Price");
                if (!aligned && pass == 1) requests.Add("Volume");
                CheckAudit4(await context.TranslateTextAsync("Price", CancellationToken.None), question, primed ? 2 : pass);
                if (!primed && pass == 1) requests.Add("Price");
                CollectionAssert.AreEqual(requests, handler.Inputs);
            }
        }

        private static void CheckAudit4(TranslationResult result, string expected, int pass, bool valid = true)
        {
            Assert.AreEqual(expected, result.Text);
            Assert.AreEqual(valid ? expected : "", result.BilingualText);
            Assert.AreEqual(valid, result.Changed);
            Assert.AreEqual(!valid, result.NeedsReview);
            Assert.AreEqual(valid && pass == 2, result.FromCache);
            Assert.IsFalse(result.Partial);
            Assert.AreEqual(0, result.PromptEchoReviews);
            foreach (var state in result.Paragraphs)
                Assert.AreEqual(valid ? ParagraphKind.Clean : ParagraphKind.Failed, state.Kind);
        }

        [DataTestMethod]
        [DataRow("Inspect the hot segment.")]
        [DataRow("Inspect the hot section.")]
        [DataRow("Inspect the OT segment.")]
        [DataRow("Inspect the hot keeper.")]
        [DataRow("Inspect the segment of the hot section.")]
        public async Task Audit4Segment(string answer)
        {
            const string source = "检查过热的区段。";
            var settings = Settings();
            settings.SourceLanguage = "简体中文";
            settings.TargetLanguage = "英语";
            var handler = new Handler { Reply = _ => answer };
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                CheckAudit4(await client.TranslateDetailedAsync(source, settings, CancellationToken.None), answer, pass);
                CollectionAssert.AreEqual(new[] { source }, handler.Inputs);
            }
        }

        [DataTestMethod]
        [DataRow(75, 0)]
        [DataRow(76, 0)]
        [DataRow(80, 0)]
        [DataRow(90, 0)]
        [DataRow(99, 0)]
        [DataRow(100, 0)]
        [DataRow(101, 0)]
        [DataRow(120, 0)]
        [DataRow(137, 0)]
        [DataRow(8, 0)]
        [DataRow(12, 0)]
        [DataRow(16, 0)]
        [DataRow(12, -1)]
        [DataRow(16, 1)]
        [DataRow(12, 2)]
        [DataRow(12, 3)]
        [DataRow(16, 3)]
        [DataRow(16, -1)]
        [DataRow(12, 1)]
        public async Task Audit4List(int n, int delta)
        {
            var source = string.Join("/", Enumerable.Repeat("갑", n).Concat(Enumerable.Repeat("을", n)));
            var answer = string.Join("/", Enumerable.Repeat("A", 2 * n)) + " / " +
                string.Join(" / ", Enumerable.Repeat("A", n + delta));
            // With two fewer forced singles, there are multiple positions
            // for the two remaining singles in the unspaced part.
            if (delta == 2) answer = string.Join("/", Enumerable.Repeat("A", 2 * n + 2)) + " / " +
                string.Join(" / ", Enumerable.Repeat("A", n - 2));
            // The n-1 isolated singles force every two-atom group to
            // stay intact. Only the three-atom group has two allocations.
            if (delta == 3) answer = string.Join(" / ", Enumerable.Repeat("A/A", n - 1)
                .Concat(new[] { "A/A/A" }).Concat(Enumerable.Repeat("A", n - 1)));
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            settings.Glossary = "갑=A/A\n을=A";
            settings.MaxCharactersPerChunk = 5000;
            var handler = new Handler { Reply = _ => answer };
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var valid = delta == 0;
                CheckAudit4(await client.TranslateDetailedAsync(source, settings, CancellationToken.None),
                    valid ? answer : source, pass, valid);
                CollectionAssert.AreEqual(Enumerable.Repeat(source, valid ? 1 : 2 * pass).ToArray(), handler.Inputs);
            }
        }

        [DataTestMethod]
        [DataRow(false, false)]
        [DataRow(true, false)]
        [DataRow(false, true)]
        [DataRow(true, true)]
        public async Task Audit4Fallback(bool fallback, bool anchored)
        {
            var a = anchored ? "Open the lamp 12 V." : "Open the lamp.";
            var b = anchored ? "Close the door 12 V." : "Close the door.";
            var source = "  " + a + "  \r  " + b + "  ";
            var first = anchored ? "  打开灯12 V。  " : "  打开灯。  ";
            var last = anchored ? "  关门12 V。  " : "  关门。  ";
            var expected = first + "\r" + last;
            var settings = Settings();
            settings.SourceLanguage = "英语";
            var handler = new Handler();
            handler.Reply = _ => !fallback ? expected : handler.Inputs.Count <= 2 ? "坏" :
                handler.Inputs.Count == 3 ? first : last;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                CheckAudit4(result, expected, pass);
                CollectionAssert.AreEqual(fallback ? new[] { source, "  " + a + "  ⟦OT_KEEP_0001⟧  " + b + "  ", a, b } :
                    new[] { source }, handler.Inputs);
                Assert.AreEqual(2, result.Paragraphs.Count);
                Assert.AreEqual(fallback && pass == 1 ? 2 : 0, result.FallbackTranslatedParagraphs);
                if (anchored)
                    CollectionAssert.AreEqual(new[] { (16, 4, 5, 4), (17, 4, 4, 4) },
                        result.Paragraphs.Select(p => p.Anchors.Single()).Select(x =>
                            (x.Start, x.Length, x.TargetStart, x.TargetLength)).ToArray());
            }
        }

        [TestMethod]
        public async Task Audit4ArabicRequest()
        {
            var prefix = string.Concat(Enumerable.Repeat("باب ", 123));
            const string word = "كهربائي\u0889يون.";
            const string first = "请再次检查所有电灯并记录现场情况。";
            var settings = Settings();
            settings.SourceLanguage = "阿拉伯语";
            settings.MaxCharactersPerChunk = 500;
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? first +
                (handler.Inputs[0] == prefix ? "" : "\u0889") : "后续。";
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(prefix + word, settings, CancellationToken.None);
                CollectionAssert.AreEqual(new[] { prefix, word }, handler.Inputs);
                CheckAudit4(result, first + "后续。", pass);
            }
        }

        [DataTestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public async Task Audit4Atomic(bool arabic)
        {
            var prefix = arabic ? string.Concat(Enumerable.Repeat("باب ", 123)) :
                string.Concat(Enumerable.Repeat("Check fan ", 50));
            var word = arabic ? "كهربائي\u0889يون." : "⟦Open the lamp⟧.";
            var settings = Settings();
            settings.SourceLanguage = arabic ? "阿拉伯语" : "英语";
            settings.MaxCharactersPerChunk = 500;
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count % 3 == 1 ? "请逐项检查风扇并记录每次检查结果。" :
                arabic ? "⟦OT_SEG_33⟧" : "请⟧开灯⟦。";
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(prefix + word, settings, CancellationToken.None);
                CheckAudit4(result, prefix + word, pass, false);
                CollectionAssert.AreEqual(Enumerable.Range(0, pass).SelectMany(_ => new[] { prefix, word, word }).ToArray(), handler.Inputs);
            }
        }

        [DataTestMethod]
        [DataRow("F/Chip/Mobile", true)]
        [DataRow("Mobile/F/Chip", true)]
        [DataRow("F/Chip", false)]
        [DataRow("F/Chip/F/Chip", false)]
        [DataRow("F/Chip/Mobile/X", false)]
        [DataRow("F/Chip/Mobile-X", false)]
        [DataRow("F/Chip//Mobile", false)]
        [DataRow("F/Chip / Mobile", true)]
        [DataRow("Mobile / F/Chip", true)]
        [DataRow("F/Chip/Mobile/Extra", false)]
        [DataRow("F/Chip / Mobile / Extra", false)]
        [DataRow("F/Chip / Mobile /", false)]
        [DataRow("/ F/Chip / Mobile", false)]
        public async Task AuditCompoundList(string answer, bool valid)
        {
            const string source = "모듈/모바일";
            var settings = Settings();
            settings.SourceLanguage = "韩语";
            settings.Glossary = "모듈=F/Chip\n모바일=Mobile";
            var handler = new Handler { Reply = _ => answer };
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(valid ? answer : source, result.Text);
                Assert.AreEqual(valid ? answer : "", result.BilingualText);
                Assert.AreEqual(valid ? ParagraphKind.Clean : ParagraphKind.Failed, result.Paragraphs.Single().Kind);
                Assert.AreEqual(valid, result.Changed);
                Assert.AreEqual(!valid, result.NeedsReview);
                Assert.AreEqual(valid && pass == 2, result.FromCache);
                Assert.AreEqual(0, result.PromptEchoReviews);
                CollectionAssert.AreEqual(Enumerable.Repeat(source, valid ? 1 : 2 * pass).ToArray(), handler.Inputs);
                var right = answer.Contains(" / ") ? 9 : 7;
                if (valid)
                    CollectionAssert.AreEqual(new[] { (0, 2, answer[0] == 'F' ? 0 : right, 6), (3, 3, answer[0] == 'F' ? right : 0, 6) },
                        result.Paragraphs[0].Anchors.OrderBy(a => a.Start).Select(a =>
                            (a.Start, a.Length, a.TargetStart, a.TargetLength)).ToArray());
            }
        }

        [DataTestMethod]
        [DataRow(true)]
        [DataRow(false)]
        public async Task AuditRussianWords(bool spaced)
        {
            var first = spaced ? string.Concat(Enumerable.Repeat("лампа ", 82)) : new string('я', 1201);
            var second = spaced ? "электричество." : "";
            var settings = Settings();
            settings.SourceLanguage = "俄语";
            settings.MaxCharactersPerChunk = 500;
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? "请再次检查所有电灯并记录现场情况。" : "电力。";
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync(first + second, settings, CancellationToken.None);
                CollectionAssert.AreEqual(spaced ? new[] { first, second } : new[] { first }, handler.Inputs);
                Assert.AreEqual("请再次检查所有电灯并记录现场情况。" + (spaced ? "电力。" : ""), result.Text);
                Assert.AreEqual(result.Text, result.BilingualText);
                Assert.AreEqual(ParagraphKind.Clean, result.Paragraphs.Single().Kind);
                Assert.AreEqual(pass == 2, result.FromCache);
                Assert.IsTrue(result.Changed);
                Assert.IsFalse(result.NeedsReview || result.Partial);
                Assert.AreEqual(0, result.PromptEchoReviews);
            }
        }

        [TestMethod]
        public async Task AuditMixedQuantity()
        {
            var settings = Settings();
            settings.SourceLanguage = "英语";
            var handler = new Handler { Reply = _ => "启动灯。\r请检查风扇，电流为3/4。" };
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var result = await client.TranslateDetailedAsync("Start the lamp.\rCheck the fan.", settings, CancellationToken.None);
                CollectionAssert.AreEqual(new[] { ParagraphKind.Clean, ParagraphKind.Failed },
                    result.Paragraphs.Select(p => p.Kind).ToArray());
                Assert.AreEqual("启动灯。\rCheck the fan.", result.Text);
                Assert.AreEqual("启动灯。", result.BilingualText);
                Assert.IsTrue(result.Partial && result.Changed && result.NeedsReview);
                Assert.IsFalse(result.FromCache);
                Assert.AreEqual(pass * 2, handler.Inputs.Count);
            }
        }

        [DataTestMethod]
        [DataRow("Compare API and ⟦OT_KEEP_0001⟧.", 16, 8)]
        [DataRow("Compare ⟦OT_KEEP_0001⟧ and API.", 8, 16)]
        public async Task AuditIdentity(string reply, int literal, int term)
        {
            const string source = "对照API和接口";
            var settings = Settings();
            settings.SourceLanguage = "简体中文";
            settings.TargetLanguage = "英语";
            settings.Glossary = "接口=API";
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? "Compare API." : reply;
            using var client = new TranslationClient(handler);
            for (int pass = 1; pass <= 2; pass++)
            {
                var formatted = new FormattedText(source);
                var calls = new List<(int,int,int)>();
                foreach (var end in new[] { 2, 5, 6, 8 })
                    formatted.AddRun(end, (start, length) => calls.Add((start, length, end + pass * 10)));
                var result = await formatted.TranslateAsync((text, token) => client.TranslateDetailedAsync(text, settings, token), CancellationToken.None);
                Assert.AreEqual("Compare API and API.", result.Text);
                Assert.AreEqual(ParagraphKind.Clean, result.Paragraphs.Single().Kind);
                Assert.AreEqual(pass == 2, result.FromCache);
                CollectionAssert.AreEqual(new[] { source, "对照⟦OT_KEEP_0001⟧和接口" }, handler.Inputs);
                CollectionAssert.AreEqual(new[] { (2, 3, literal, 3), (6, 2, term, 3) },
                    result.Paragraphs[0].Anchors.OrderBy(a => a.Start).Select(a =>
                        (a.Start, a.Length, a.TargetStart, a.TargetLength)).ToArray());
                var offset = pass == 1 ? 0 : 9;
                formatted.Apply(result, 20, offset);
                if (offset > 0)
                {
                    CollectionAssert.AreEqual(new[] { (0, 2, 22), (2, 3, 25), (5, 1, 26), (6, 2, 28) },
                        calls.Take(4).ToArray());
                    calls.RemoveRange(0, 4);
                }
                CollectionAssert.AreEqual(new[] { (offset, 8, 2 + pass * 10),
                    (offset + 8, 3, (literal == 8 ? 5 : 8) + pass * 10), (offset + 11, 1, 2 + pass * 10),
                    (offset + 12, 4, 6 + pass * 10), (offset + 16, 3, (literal == 16 ? 5 : 8) + pass * 10),
                    (offset + 19, 1, 6 + pass * 10) }, calls);
            }
        }

        [DataTestMethod]
        [DataRow("18-01", "Check A and QX-17-A.", "A=部件", "请检查 部件 和 QX-17-A。", null, "请检查 部件 和 QX-17-A。")]
        [DataRow("18-01", "Check A and QX-17-A.", "A=部件", "请检查 部件 和 QX-17-部件。", "请检查 部件 和 QX-17-部件。", null)]
        [DataRow("18-01", "Check A and QX-17-A.", "A=部件", "检查部件和QX-17-A、QX-17-A。", "检查部件和qx-17-a。", null)]
        [DataRow("18-01", "Check A and QX-17-A.", "A=部件\nQX-17-A=机型", "检查部件和机型。", null, "检查部件和机型。")]
        [DataRow("18-02", "对照API和接口", "接口=API", "Compare API.", "Compare ⟦OT_KEEP_0001⟧.", null)]
        [DataRow("18-02", "对照API和接口", "接口=API", "Compare API and API.", null, "Compare API and API.")]
        [DataRow("18-02", "对照API和接口", "接口=API", "Compare API.", "Compare API and ⟦OT_KEEP_0001⟧.", "Compare API and API.")]
        [DataRow("18-02", "对照API和接口", "接口=API", "Compare API.", "Compare ⟦OT_KEEP_0001⟧ and API.", "Compare API and API.")]
        [DataRow("18-03", "The lamp is ready.", "", "未翻译：The lamp is ready.", "未翻译：The lamp is ready.", null)]
        [DataRow("18-03", "The lamp is ready.", "", "OK: The lamp is ready.（未翻译）", "（未翻译）The lamp is ready. OK", null)]
        [DataRow("18-03", "The lamp is ready.", "", "The lamp is ready.（灯已就绪。）", null, "The lamp is ready.（灯已就绪。）")]
        [DataRow("18-03", "TEST is ready.", "TEST=新名", "未翻译：新名 is ready.", "未翻译：新名 is ready. OK", null)]
        [DataRow("18-03", "TEST is ready.", "TEST=新名", "新名 is ready. 未翻译", "新名 is ready. 未翻译", null)]
        [DataRow("18-04", "램프가 준비되었습니다.", "", "如果术语表或语义要求输出英文词", "如果术语表或语义要求输出英文词", null)]
        [DataRow("18-04", "Do not cross paragraph boundaries.", "", "不得跨段。", null, "不得跨段。")]
        [DataRow("18-05", "用API启动", "", "Start API-X.", "Start ⟦OT_KEEP_0001⟧-X.", null)]
        [DataRow("18-05", "用API启动", "", "Start API/X.", "Start ⟦OT_KEEP_0001⟧/X.", null)]
        [DataRow("18-05", "用API启动", "", "Start X-API.", "Start X-⟦OT_KEEP_0001⟧.", null)]
        [DataRow("18-05", "用API启动", "", "Start X/API.", "Start X/⟦OT_KEEP_0001⟧.", null)]
        [DataRow("18-05", "用API启动", "", "Start API.", null, "Start API.")]
        [DataRow("18-07", "Translation: Translation: the lamp is ready.", "", "译文：译文：灯已就绪。", null, "译文：译文：灯已就绪。")]
        [DataRow("18-07", "Translation: Translation: the lamp is ready.", "", "译文：灯已就绪。", null, "Translation: 译文：灯已就绪。")]
        [DataRow("18-07", "Translation: Translation: the lamp is ready.", "", "翻译结果：译文：译文：灯已就绪。", null, "译文：译文：灯已就绪。")]
        [DataRow("U1", "예상", "", "예상 → 预计 / 预期 / 预估", "预计", "预计")]
        [DataRow("U1", "예상", "", "예상 → 预计 / 预期 / 预估", "예상 → 预计 / 预期 / 预估", null)]
        [DataRow("U1", "예상", "", "预计／预期", "预计 / 预期", null)]
        [DataRow("U1", "예상", "", "预期", null, "预期")]
        [DataRow("U1", "예상", "", "예상 -> 预计", "예상 ⇒ 预期", null)]
        [DataRow("U1", "예상", "", "1. 预计\n2. 预期", "预计 / 预期", null)]
        [DataRow("U1", "예상", "", "预计（预期/预估）", null, "预计（预期/预估）")]
        [DataRow("U1", "예상", "", "预计/预期", "预计／预期", null)]
        [DataRow("U2", "모듈과 모바일을 확인하세요.", "모듈=Module\n모바일=Mobile", "请检查模块和移动。", "请检查Module和Mobile。", "请检查Module和Mobile。")]
        [DataRow("U2", "모듈과 모바일을 확인하세요.", "모듈=Module\n모바일=Mobile", "请检查模块和移动。", "请检查模块和移动。", null)]
        [DataRow("U2", "모듈과 모바일을 확인하세요.", "모듈=Module\n모바일=Mobile", "请检查Module和移动。", "请检查Module和Module和Mobile。", null)]
        [DataRow("U2", "모듈과 모바일을 확인하세요.", "모듈=Module\n모바일=Mobile", "请检查모듈和모바일。", null, "请检查Module和Mobile。")]
        [DataRow("U2", "모듈/모바일", "모듈=Module\n모바일=Mobile", "Module/Mobile", null, "Module/Mobile")]
        [DataRow("U2", "모듈/모바일", "모듈=Module\n모바일=Mobile", "模块/移动", "模块/移动", null)]
        [DataRow("U3", "F/Chip", "", "F/芯片", "⟦OT_KEEP_0001⟧", "F/Chip")]
        [DataRow("U3", "F/Chip", "", "F/Chip-X", "⟦OT_KEEP_0001⟧-X", null)]
        [DataRow("U3", "F/Chip", "", "F/Chip", null, "F/Chip")]
        [DataRow("U3", "F/Chip", "", "F/Chip（未翻译）", "未翻译：⟦OT_KEEP_0001⟧", null)]
        [DataRow("U3", "F/Chip", "", "F/芯片", "F/芯片", null)]
        [DataRow("U3", "Check F/Chip.", "", "请检查F/Chip。", null, "请检查F/Chip。")]
        [DataRow("U3", "Check F/Chip.", "", "请检查F/芯片。", "请检查F/芯片。", null)]
        [DataRow("U4", "W/Bond", "", "湿键合", "⟦OT_KEEP_0001⟧（金线键合/线焊）", "W/Bond")]
        [DataRow("U4", "W/Bond", "", "湿键合", "湿键合", null)]
        [DataRow("U4", "Check W/Bond.", "", "请检查W/Bond。", null, "请检查W/Bond。")]
        [DataRow("U1", "예상", "", "预计（一）", null, "预计（一）")]
        [DataRow("U1", "예상", "", "预计（第一项）", null, "预计（第一项）")]
        [DataRow("U1", "예상", "", "（一）预计（二）预期", "预计", "预计")]
        [DataRow("U1", "예상", "", "预计（“（一）预计（二）预期”）", null, "预计（“（一）预计（二）预期”）")]
        [DataRow("U1", "예상", "", "「（一）预计（二）预期」", null, "「（一）预计（二）预期」")]
        [DataRow("U1", "（一）예상（二）기대", "", "（一）预计（二）预期", null, "（一）预计（二）预期")]
        [DataRow("U1", "모듈과 모바일을 확인하세요.", "모듈=（一）模块（二）芯片\n모바일=Mobile", "检查（一）模块（二）芯片和Mobile。", null, "检查（一）模块（二）芯片和Mobile。")]
        public async Task ParagraphContract(string id, string source, string glossary, string direct, string? retry, string? expected)
        {
            var settings = Settings();
            settings.Glossary = glossary;
            if (id == "U1" || id == "U2" || source.StartsWith("램")) settings.SourceLanguage = "韩语";
            if (id == "18-02" || id == "18-05")
            {
                settings.SourceLanguage = "简体中文";
                settings.TargetLanguage = "英语";
            }
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count % 2 == 1 ? direct : retry!;
            var changed = expected != null && expected != source;
            var requests = retry == null ? 1 : 2;
            var second = source.Replace("API", "⟦OT_KEEP_0001⟧").Replace("F/Chip", "⟦OT_KEEP_0001⟧")
                .Replace("W/Bond", "⟦OT_KEEP_0001⟧");
            using (var client = new TranslationClient(handler))
            {
                for (var pass = 1; pass <= 2; pass++)
                {
                    var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                    Assert.AreEqual(expected ?? source, result.Text, id);
                    Assert.AreEqual(expected == null ? ParagraphKind.Failed : changed ? ParagraphKind.Clean :
                        ParagraphKind.ModelSame, result.Paragraphs.Single().Kind);
                    Assert.AreEqual(changed ? expected : "", result.BilingualText);
                    CollectionAssert.AreEqual(new[] { changed }, result.ChangedParagraphs);
                    Assert.AreEqual(changed, result.Changed);
                    Assert.AreEqual(expected == null, result.NeedsReview);
                    Assert.IsFalse(result.Partial);
                    Assert.AreEqual(pass == 2 && expected != null, result.FromCache);
                    Assert.AreEqual(source.StartsWith("램") ? 1 : 0, result.PromptEchoReviews);
                    Assert.AreEqual(0, result.FallbackReviewParagraphs + result.FallbackTranslatedParagraphs);
                    Assert.AreEqual(source, result.Paragraphs[0].Source);
                    Assert.AreEqual(expected ?? source, result.Paragraphs[0].Text);
                    if (id == "18-02")
                        Assert.AreEqual(changed && retry != null ? 2 : 0, result.Paragraphs[0].Anchors.Count);
                    var rounds = expected == null ? pass : 1;
                    CollectionAssert.AreEqual(Enumerable.Range(0, rounds).SelectMany(_ =>
                        requests == 1 ? new[] { source } : new[] { source, second }).ToArray(), handler.Inputs);
                    foreach (var prompt in handler.Prompts)
                    {
                        if (source.StartsWith("램")) StringAssert.Contains(prompt, direct);
                        if (id == "U2")
                        {
                            StringAssert.Contains(prompt, "모듈 → Module");
                            StringAssert.Contains(prompt, "모바일 → Mobile");
                        }
                    }
                }
            }
        }

        [DataTestMethod]
        [DataRow("\u2028")]
        [DataRow("\u2029")]
        [DataRow("\v")]
        [DataRow("\f")]
        public async Task GlossarySoftBoundary_18_10(string separator)
        {
            var settings = Settings();
            settings.Glossary = "TEST=首" + separator + "次";
            var handler = new Handler();
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync("TEST", settings, CancellationToken.None);
                Assert.AreEqual("首", result.Text);
                Assert.AreEqual("首", result.BilingualText);
                CollectionAssert.AreEqual(new[] { true }, result.ChangedParagraphs);
                Assert.AreEqual(0, handler.Inputs.Count);
            }
        }

        [TestMethod]
        public async Task LabelAndWrapperMatrix_18_07()
        {
            var settings = Settings();
            var handler = new Handler();
            using (var client = new TranslationClient(handler))
            {
                for (var count = 0; count <= 2; count++)
                for (var wrappers = 0; wrappers <= 3; wrappers++)
                {
                    settings.Model = Guid.NewGuid().ToString("N");
                    var source = string.Concat(Enumerable.Repeat("Translation: ", count)) + "The lamp is ready.";
                    var expected = string.Concat(Enumerable.Repeat("译文：", count)) + "灯上写着“译文：就绪”。";
                    var reply = string.Concat(Enumerable.Repeat("翻译结果：", wrappers)) + expected;
                    if (wrappers == 3) reply = "原文：“" + source + "” 译文：" + reply;
                    handler.Reply = _ => reply;
                    for (var pass = 0; pass < 2; pass++)
                    {
                        var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                        Assert.AreEqual(expected, result.Text, reply);
                        Assert.AreEqual(expected, result.BilingualText);
                        Assert.AreEqual(pass == 1, result.FromCache);
                        Assert.AreEqual(ParagraphKind.Clean, result.Paragraphs.Single().Kind);
                        Assert.AreEqual(count * 4 + wrappers + 1, handler.Inputs.Count);
                    }
                }
            }
        }

        [TestMethod]
        public async Task GroupAndStandaloneDoNotShareCache()
        {
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? "首项⟦OT_SEG_01⟧末项" : "独立首项";
            var settings = Settings();
            using (var client = new TranslationClient(handler))
            {
                var context = new TranslationClient.ContextTranslator(client, settings);
                var group = await context.TranslateGroupAsync(new[] { "First", "Last" }, CancellationToken.None);
                CollectionAssert.AreEqual(new[] { "首项", "末项" }, group.Select(r => r.Text).ToArray());
                var first = await context.TranslateTextAsync("First", CancellationToken.None);
                var second = await context.TranslateTextAsync("First", CancellationToken.None);
                Assert.AreEqual("独立首项", first.Text);
                Assert.AreEqual(first.Text, second.Text);
                Assert.IsFalse(first.FromCache);
                Assert.IsTrue(second.FromCache);
                CollectionAssert.AreEqual(new[] { "First\n⟦OT_SEG_01⟧\nLast", "First" }, handler.Inputs);
            }
        }

        [TestMethod]
        public async Task IssuedPromptKeysIncludeOnlyMatchedPairs()
        {
            var settings = Settings();
            settings.BaseUrl = "https://api.openai.com/v1";
            settings.Glossary = "A=零件\nB=器件\nC=未使用";
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? "检查零件和零件。" : "检查器件。";
            using (var client = new TranslationClient(handler))
            {
                Assert.AreEqual("检查零件和零件。", await client.TranslateAsync("Check A and A.", settings, CancellationToken.None));
                Assert.AreEqual("检查器件。", await client.TranslateAsync("Check B.", settings, CancellationToken.None));
                CollectionAssert.AreEqual(new[] { "Check A and A.", "Check B." }, handler.Inputs);
                Assert.AreEqual(2, handler.CacheKeys.Count);
                Assert.AreNotEqual(handler.CacheKeys[0], handler.CacheKeys[1]);
                for (var i = 0; i < 2; i++)
                {
                    var prompt = handler.Prompts[i];
                    var expected = i == 0 ? "A → 零件" : "B → 器件";
                    Assert.AreEqual(expected, prompt.Substring(prompt.LastIndexOf('\n') + 1));
                    Assert.IsFalse(prompt.Contains("未使用"));
                    using (var sha = System.Security.Cryptography.SHA256.Create())
                    {
                        var bytes = sha.ComputeHash(System.Text.Encoding.UTF8.GetBytes(prompt));
                        Assert.AreEqual("ot-" + Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_'),
                            handler.CacheKeys[i]);
                    }
                }
            }
        }

        [DataTestMethod]
        [DataRow("First", "上一次结果没有完成翻译", false)]
        [DataRow("用API启动", "每个 ⟦OT_KEEP_0001⟧ 类标记原样保留一次", true)]
        [DataRow("用API启动", "不得跨段。", false)]
        public async Task RetryEchoUsesIssuedClauses(string source, string fragment, bool protectedEcho)
        {
            var settings = Settings();
            if (source.Contains("API")) settings.SourceLanguage = "简体中文";
            var handler = new Handler();
            handler.Reply = _ => handler.Inputs.Count % 2 == 1 ? source : fragment;
            using (var client = new TranslationClient(handler))
            {
                for (var pass = 1; pass <= 2; pass++)
                {
                    var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                    Assert.AreEqual(source, result.Text);
                    Assert.AreEqual("", result.BilingualText);
                    Assert.AreEqual(ParagraphKind.Failed, result.Paragraphs.Single().Kind);
                    Assert.IsFalse(result.FromCache || result.Changed);
                    Assert.AreEqual(fragment == "不得跨段。" ? 0 : 1, result.PromptEchoReviews);
                    Assert.AreEqual(2 * pass, handler.Inputs.Count);
                    StringAssert.Contains(handler.Prompts.Last(), fragment);
                    Assert.AreEqual(protectedEcho || fragment == "不得跨段。", handler.Inputs.Last().Contains("OT_KEEP"));
                }
            }
        }
    }
}
