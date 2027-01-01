using System;
using System.Collections.Generic;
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
    public class MixedParagraphFallbackTests
    {
        private static readonly string[] Sources = {
            "SESS 기능은 정상적으로 동작하며 모든 검사가 완료되었습니다.",
            "PKG 장비는 정상적으로 동작하며 모든 검사가 완료되었습니다.",
            "IT 부서는 정상적으로 동작하며 모든 검사가 완료되었습니다." };
        private static readonly string[] Outputs = { "SESS 功能正常运行且所有检查已完成。", "PKG 设备正常运行且所有检查已完成。", "IT 部门正常运行且所有检查已完成。" };
        private const string BrokenTokens = "⟦OT_KEEP_9999⟧ 未通过保护验证。";
        private sealed class Handler : HttpMessageHandler
        {
            private readonly Func<string, int, string> _reply;
            private readonly ProviderKind _provider;
            public Func<string, HttpStatusCode>? StatusForInput;
            public readonly List<string> Inputs = new List<string>();
            public Handler(ProviderKind provider, Func<string, int, string> reply) { _provider = provider; _reply = reply; }
            protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
            {
                token.ThrowIfCancellationRequested();
                var json = new JavaScriptSerializer();
                var body = (Dictionary<string, object>)json.DeserializeObject(await request.Content.ReadAsStringAsync());
                var messages = (object[])body["messages"];
                var input = (string)((Dictionary<string, object>)messages[1])["content"];
                Inputs.Add(input);
                var response = _reply(input, Inputs.Count);
                return new HttpResponseMessage(StatusForInput?.Invoke(input) ?? HttpStatusCode.OK) { Content = new StringContent(json.Serialize(
                    _provider == ProviderKind.Ollama ? (object)new { message = new { content = response }, done_reason = "stop" }
                    : new { choices = new[] { new { message = new { content = response }, finish_reason = "stop" } } })) };
            }
        }
        private static TranslationSettings Settings(ProviderKind provider = ProviderKind.OpenAiCompatible, string source = "韩语") => new TranslationSettings {
            Provider = provider, BaseUrl = "http://mixed-test.invalid/v1", Model = Guid.NewGuid().ToString("N"), SourceLanguage = source, TargetLanguage = "简体中文" };
        private static string WholeFailure(string input) => input.Contains("OT_KEEP") ? BrokenTokens
            : string.Join("\r", Outputs).Replace("PKG", "pkg");
        private static string ParagraphOutput(string input, bool badMiddle = false)
        {
            if (input.Contains("OT_KEEP")) return BrokenTokens;
            for (var i = 0; i < Sources.Length; i++)
                if (input == Sources[i]) return badMiddle && i == 1 ? Outputs[i].Replace("PKG", "pkg") : Outputs[i];
            if (input == "Only English") Assert.Fail("A fully protected paragraph must not call the model.");
            throw new AssertFailedException("Unexpected test input");
        }

        [DataTestMethod]
        [DataRow(ProviderKind.OpenAiCompatible)]
        [DataRow(ProviderKind.Ollama)]
        public async Task WholeProtectionFailure_ThreeParagraphsTranslateWithoutReview(ProviderKind provider)
        {
            var source = string.Join("\r", Sources);
            var handler = new Handler(provider, (input, call) => call == 1 ? "段界丢失" : call == 2 ? BrokenTokens : ParagraphOutput(input));
            using (var client = new TranslationClient(handler))
            {
                var settings = Settings(provider);
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(string.Join("\r", Outputs), result.Text);
                Assert.IsTrue(result.Changed); Assert.IsFalse(result.NeedsReview);
                Assert.AreEqual(3, result.FallbackTranslatedParagraphs); Assert.AreEqual(0, result.FallbackReviewParagraphs);
                Assert.AreEqual(5, handler.Inputs.Count);
                var cached = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.IsTrue(cached.FromCache); Assert.AreEqual(5, handler.Inputs.Count);
            }
        }

        [DataTestMethod]
        [DataRow(ProviderKind.OpenAiCompatible)]
        [DataRow(ProviderKind.Ollama)]
        public async Task OneParagraphStillFails_PreservesOnlyItsOriginalAndMarksPartialReview(ProviderKind provider)
        {
            var source = string.Join("\r\n", Sources);
            var handler = new Handler(provider, (input, call) => input.Contains("\r\n") ? WholeFailure(input) : ParagraphOutput(input, true));
            using (var client = new TranslationClient(handler))
            {
                var settings = Settings(provider);
                var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.AreEqual(Outputs[0] + "\r\n" + Sources[1] + "\r\n" + Outputs[2], result.Text);
                Assert.IsTrue(result.Changed); Assert.IsTrue(result.NeedsReview);
                Assert.AreEqual(2, result.FallbackTranslatedParagraphs); Assert.AreEqual(1, result.FallbackReviewParagraphs);
                Assert.IsFalse(result.Text.Contains("OT_KEEP")); Assert.AreEqual(6, handler.Inputs.Count);
                var summary = new TranslationTaskSummary(1); summary.Record(result);
                Assert.AreEqual(1, summary.Translated); Assert.AreEqual(1, summary.NeedsReview);
                Assert.AreEqual(1, summary.TextPartiallyTranslated); Assert.AreEqual(0, summary.TextUnchangedNeedsReview);
                Assert.AreEqual(2, summary.FallbackTranslatedParagraphs); Assert.AreEqual(1, summary.FallbackReviewParagraphs);
                var again = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                Assert.IsFalse(again.FromCache); Assert.AreEqual(result.Text, again.Text); Assert.AreEqual(12, handler.Inputs.Count);
            }
        }

        [DataTestMethod]
        [DataRow("\r\n")]
        [DataRow("\r")]
        [DataRow("\n")]
        [DataRow("\v")]
        [DataRow("\f")]
        [DataRow("\u2028")]
        [DataRow("\u2029")]
        public async Task Fallback_PreservesSeparatorsBlankParagraphsAndEdgeWhitespace(string separator)
        {
            var prose = "  " + Sources[0] + "\t" + separator + Sources[1];
            var blank = separator + " \t" + separator;
            var source = separator + prose + blank + Sources[2] + separator;
            var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) => call <= 2 ? WholeFailure(input) : ParagraphOutput(input));
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, Settings(), CancellationToken.None);
                Assert.AreEqual(separator + "  " + Outputs[0] + "\t" + separator + Outputs[1] + blank + Outputs[2] + separator, result.Text);
                Assert.AreEqual(prose, handler.Inputs[0]);
                Assert.AreEqual(5, handler.Inputs.Count);
                Assert.AreEqual(2, result.FallbackTranslatedParagraphs);
                Assert.IsFalse(result.NeedsReview);
            }
        }

        [DataTestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public async Task FailedWholeBlockBeforeLocalTermProjectsOnlyTranslatedParagraph(bool bilingual)
        {
            const string source = "First line\rSecond line\rTEST";
            const string replaced = "First line\rSecond line\r新名";
            var settings = Settings(source: "自动检测");
            settings.Glossary = "TEST=新名";
            var handler = new Handler(settings.Provider, (_, call) => "按目标语言自然调整语序");
            using (var client = new TranslationClient(handler))
            {
                for (var pass = 1; pass <= 2; pass++)
                {
                    var spans = new List<(int, int, int)>();
                    var content = new FormattedText(source);
                    content.AddRun(11, (start, length) => spans.Add((start, length, 1)));
                    content.AddRun(23, (start, length) => spans.Add((start, length, 2)));
                    content.AddRun(source.Length, (start, length) => spans.Add((start, length, 3)));
                    var result = await content.TranslateAsync((text, token) =>
                        client.TranslateDetailedAsync(text, settings, token), CancellationToken.None);
                    Assert.AreEqual(replaced, result.Text);
                    Assert.AreEqual("新名", result.BilingualText);
                    CollectionAssert.AreEqual(new[] { false, false, true }, result.ChangedParagraphs);
                    Assert.IsTrue(result.Partial && result.Changed && result.NeedsReview);
                    Assert.IsFalse(result.FromCache);
                    Assert.AreEqual(1, result.PromptEchoReviews);
                    Assert.AreEqual(pass * 2, handler.Inputs.Count);
                    Assert.AreEqual("First line\rSecond line", handler.Inputs[2 * pass - 2]);
                    Assert.AreEqual("First line⟦OT_KEEP_0001⟧Second line", handler.Inputs[2 * pass - 1]);
                    var prefix = bilingual ? source + "\r" : "";
                    var body = bilingual ? result.BilingualText : result.Text;
                    Assert.AreEqual(bilingual ? source + "\r新名" : replaced, prefix + body);
                    content.Apply(result, body.Length, prefix.Length, restoreSource: false);
                    CollectionAssert.AreEqual(bilingual ? new[] { (28, 2, 3) } :
                        new[] { (0, 11, 1), (11, 12, 2), (23, 2, 3) }, spans);
                }
            }
        }

        [TestMethod]
        public async Task AlignedBlockRetriesOnlyFailedMiddleAndOmitsItFromBilingualText()
        {
            var source = string.Join("\r\n", Sources);
            var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) =>
                call == 1 ? Outputs[0] + "\r\n" + Sources[1] + "\r\n" + Outputs[2] : "请翻译以下内容");
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, Settings(), CancellationToken.None);
                Assert.AreEqual(Outputs[0] + "\r\n" + Sources[1] + "\r\n" + Outputs[2], result.Text);
                Assert.AreEqual(Outputs[0] + "\r\n" + Outputs[2], result.BilingualText);
                Assert.IsTrue(result.Partial && result.NeedsReview);
                Assert.AreEqual(1, result.PromptEchoReviews);
                Assert.AreEqual(2, handler.Inputs.Count);
                Assert.IsFalse(handler.Inputs[1].Contains("SESS"));
            }
        }

        [TestMethod]
        public async Task AutomaticSource_MultilineSuccessStillUsesOneRequest()
        {
            var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) => string.Join("\r", Outputs));
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(string.Join("\r", Sources), Settings(source: "自动检测"), CancellationToken.None);
                Assert.IsFalse(result.NeedsReview); Assert.AreEqual(1, handler.Inputs.Count);
                Assert.AreEqual(0, result.FallbackTranslatedParagraphs);
            }
        }

        [TestMethod]
        public async Task AutomaticSource_UnchangedMultilineDoesNotEnterMixedFallback()
        {
            var source = string.Join("\r", Sources);
            var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) => source);
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, Settings(source: "自动检测"), CancellationToken.None);
                Assert.AreEqual(source, result.Text); Assert.IsTrue(result.NeedsReview);
                Assert.AreEqual(2, handler.Inputs.Count); Assert.AreEqual(0, result.FallbackReviewParagraphs);
            }
        }

        [TestMethod]
        public async Task ValidWholeProtectedRetry_DoesNotAddParagraphRequests()
        {
            var source = string.Join("\r", Sources);
            var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) => {
                if (call == 1) return WholeFailure(input);
                var translated = input;
                for (var i = 0; i < Sources.Length; i++)
                    translated = translated.Replace(Sources[i].Substring(Sources[i].IndexOf(' ')), Outputs[i].Substring(Outputs[i].IndexOf(' ')));
                return translated;
            });
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, Settings(), CancellationToken.None);
                Assert.AreEqual(string.Join("\r", Outputs), result.Text); Assert.IsFalse(result.NeedsReview);
                Assert.AreEqual(2, handler.Inputs.Count); Assert.AreEqual(0, result.FallbackTranslatedParagraphs);
            }
        }

        [TestMethod]
        public async Task ValidWholeMixedTranslation_DoesNotAddParagraphRequests()
        {
            var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) => string.Join("\r", Outputs));
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(string.Join("\r", Sources), Settings(), CancellationToken.None);
                Assert.IsFalse(result.NeedsReview); Assert.AreEqual(1, handler.Inputs.Count);
                Assert.AreEqual(0, result.FallbackTranslatedParagraphs);
            }
        }

        [TestMethod]
        public async Task SingleMixedParagraph_SuccessStillUsesOneRequest()
        {
            var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) => Outputs[0]);
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(Sources[0], Settings(), CancellationToken.None);
                Assert.AreEqual(Outputs[0], result.Text); Assert.IsFalse(result.NeedsReview); Assert.AreEqual(1, handler.Inputs.Count);
            }
        }

        [TestMethod]
        public async Task SingleMixedParagraph_FailureIsStillBoundedToTwoRequests()
        {
            var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) => input.Contains("OT_KEEP") ? BrokenTokens : Outputs[0].Replace("SESS", "sess"));
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(Sources[0] + "\r\n\r\n", Settings(), CancellationToken.None);
                Assert.AreEqual(Sources[0] + "\r\n\r\n", result.Text); Assert.IsTrue(result.NeedsReview);
                Assert.IsFalse(result.Changed); Assert.AreEqual(2, handler.Inputs.Count);
            }
        }

        [TestMethod]
        public async Task AllParagraphsFail_LeavesWholeOriginalAndReportsUnchanged()
        {
            var source = string.Join("\r", Sources);
            var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) => input.Contains("OT_KEEP") ? BrokenTokens : "已翻译但英文缩写全部丢失。");
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(source, Settings(), CancellationToken.None);
                Assert.AreEqual(source, result.Text); Assert.IsFalse(result.Changed); Assert.IsTrue(result.NeedsReview);
                Assert.AreEqual(3, result.FallbackReviewParagraphs); Assert.AreEqual(8, handler.Inputs.Count);
                var summary = new TranslationTaskSummary(1); summary.Record(result);
                Assert.AreEqual(1, summary.TextUnchangedNeedsReview); Assert.AreEqual(0, summary.TextPartiallyTranslated);
            }
        }

        [TestMethod]
        public async Task FullyProtectedParagraph_RemainsExactWithoutRequestOrReview()
        {
            var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) => ParagraphOutput(input));
            using (var client = new TranslationClient(handler))
            {
                var result = await client.TranslateDetailedAsync(Sources[0] + "\rOnly English\r" + Sources[1], Settings(), CancellationToken.None);
                Assert.AreEqual(Outputs[0] + "\rOnly English\r" + Outputs[1], result.Text);
                Assert.IsFalse(result.NeedsReview); Assert.AreEqual(2, handler.Inputs.Count);
            }
        }

        [TestMethod]
        public async Task UserCancelDuringParagraphFallback_StopsBeforeFollowingParagraphs()
        {
            using (var cancellation = new CancellationTokenSource())
            {
                var handler = new Handler(ProviderKind.OpenAiCompatible, (input, call) => {
                    if (call <= 2) return BrokenTokens;
                    cancellation.Cancel(); return Outputs[0]; });
                using (var client = new TranslationClient(handler))
                    await Assert.ThrowsExceptionAsync<OperationCanceledException>(() => client.TranslateDetailedAsync(string.Join("\r", Sources), Settings(), cancellation.Token));
                Assert.AreEqual(3, handler.Inputs.Count);
            }
        }

        private const string PureMiddle = "장비는 정상적으로 동작하며 모든 검사가 완료되었습니다.";

        [DataTestMethod]
        [DataRow(ProviderKind.OpenAiCompatible)]
        [DataRow(ProviderKind.Ollama)]
        public async Task EmptyPureMiddleTwice_PreservesThatParagraphContinuesAndDoesNotCache(ProviderKind provider)
        {
            var source = Sources[0] + "\r\n  " + PureMiddle + "\t\r\n" + Sources[2];
            var handler = new Handler(provider, (input, call) => input.Contains("\r\n") ? WholeFailure(input)
                : input == PureMiddle ? " \t" : ParagraphOutput(input));
            using (var client = new TranslationClient(handler))
            {
                var settings = Settings(provider);
                for (var run = 1; run <= 2; run++)
                {
                    var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                    Assert.AreEqual(Outputs[0] + "\r\n  " + PureMiddle + "\t\r\n" + Outputs[2], result.Text);
                    Assert.IsTrue(result.Changed); Assert.IsTrue(result.NeedsReview); Assert.IsFalse(result.FromCache);
                    Assert.AreEqual(2, result.FallbackTranslatedParagraphs); Assert.AreEqual(1, result.FallbackReviewParagraphs);
                    Assert.AreEqual(6 * run, handler.Inputs.Count);
                    var summary = new TranslationTaskSummary(1); summary.Record(result);
                    Assert.AreEqual(1, summary.Translated); Assert.AreEqual(1, summary.TextPartiallyTranslated);
                }
            }
        }

        [DataTestMethod]
        [DataRow(ProviderKind.OpenAiCompatible)]
        [DataRow(ProviderKind.Ollama)]
        public async Task EmptyStandaloneParagraphTwice_StillFailsRatherThanClaimingSuccess(ProviderKind provider)
        {
            var handler = new Handler(provider, (input, call) => "");
            using (var client = new TranslationClient(handler))
                await Assert.ThrowsExceptionAsync<EmptyTranslationResponseException>(() =>
                    client.TranslateDetailedAsync(PureMiddle, Settings(provider), CancellationToken.None));
            Assert.AreEqual(2, handler.Inputs.Count);
        }

        [DataTestMethod]
        [DataRow(ProviderKind.OpenAiCompatible)]
        [DataRow(ProviderKind.Ollama)]
        public async Task Fallback_UnauthorizedMiddleIsNotConvertedToReview(ProviderKind provider)
        {
            var source = Sources[0] + "\r" + PureMiddle + "\r" + Sources[2];
            var handler = new Handler(provider, (input, call) => call <= 2 ? (call == 1 ? "未保留英文缩写。" : BrokenTokens)
                : input == PureMiddle ? "unauthorized" : ParagraphOutput(input));
            handler.StatusForInput = input => input == PureMiddle ? HttpStatusCode.Unauthorized : HttpStatusCode.OK;
            using (var client = new TranslationClient(handler))
            {
                var error = await Assert.ThrowsExceptionAsync<InvalidOperationException>(() =>
                    client.TranslateDetailedAsync(source, Settings(provider), CancellationToken.None));
                StringAssert.Contains(error.Message, "401");
            }
            Assert.AreEqual(4, handler.Inputs.Count); Assert.IsFalse(handler.Inputs.Contains(Sources[2]));
        }

        [DataTestMethod]
        [DataRow(ProviderKind.OpenAiCompatible)]
        [DataRow(ProviderKind.Ollama)]
        public async Task Fallback_NetworkFailureMiddlePropagatesAfterExistingRetries(ProviderKind provider)
        {
            var failure = new HttpRequestException("synthetic network failure");
            var handler = new Handler(provider, (input, call) => call <= 2 ? (call == 1 ? "未保留英文缩写。" : BrokenTokens)
                : input == PureMiddle ? throw failure : ParagraphOutput(input));
            using (var client = new TranslationClient(handler))
                Assert.AreSame(failure, await Assert.ThrowsExceptionAsync<HttpRequestException>(() =>
                    client.TranslateDetailedAsync(Sources[0] + "\r" + PureMiddle + "\r" + Sources[2], Settings(provider), CancellationToken.None)));
            Assert.AreEqual(6, handler.Inputs.Count); Assert.IsFalse(handler.Inputs.Contains(Sources[2]));
        }

        [DataTestMethod]
        [DataRow(ProviderKind.OpenAiCompatible)]
        [DataRow(ProviderKind.Ollama)]
        public async Task Fallback_CancelDuringEmptyRetryDoesNotContinue(ProviderKind provider)
        {
            using (var cancellation = new CancellationTokenSource())
            {
                var handler = new Handler(provider, (input, call) => {
                    if (call <= 2) return call == 1 ? "未保留英文缩写。" : BrokenTokens;
                    if (input == PureMiddle) { if (call == 5) cancellation.Cancel(); return ""; }
                    return ParagraphOutput(input);
                });
                using (var client = new TranslationClient(handler))
                    await Assert.ThrowsExceptionAsync<OperationCanceledException>(() => client.TranslateDetailedAsync(
                        Sources[0] + "\r" + PureMiddle + "\r" + Sources[2], Settings(provider), cancellation.Token));
                Assert.AreEqual(5, handler.Inputs.Count); Assert.IsFalse(handler.Inputs.Contains(Sources[2]));
            }
        }

        [DataTestMethod]
        [DataRow("18-06", "The lamp is ready.\rThe fan is ready.", "灯已就绪。\rThe fan is ready.", "灯已就绪。", true)]
        [DataRow("18-08", "W/Bond\rW/Bond", "W/Bond\rW/Bond", "", false)]
        public async Task AlignedRecoveryAndSameReplay(string id, string source, string replacement, string bilingual, bool partial)
        {
            var settings = Settings(source: "自动检测");
            var handler = new Handler(settings.Provider, (_, call) => !partial ? "W/Bond（金线键合）\rW/Bond（金线键合）" :
                call % 2 == 1 ? "丢失段界" : "灯已就绪。⟦OT_KEEP_0001⟧按目标语言自然调整语序");
            using (var client = new TranslationClient(handler))
            {
                for (var pass = 1; pass <= 2; pass++)
                {
                    var result = await client.TranslateDetailedAsync(source, settings, CancellationToken.None);
                    Assert.AreEqual(replacement, result.Text, id);
                    CollectionAssert.AreEqual(partial ? new[] { ParagraphKind.Clean, ParagraphKind.Failed } :
                        new[] { ParagraphKind.ModelSame, ParagraphKind.ModelSame }, result.Paragraphs.Select(p => p.Kind).ToArray());
                    Assert.AreEqual(bilingual, result.BilingualText);
                    CollectionAssert.AreEqual(new[] { partial, false }, result.ChangedParagraphs);
                    Assert.AreEqual(partial, result.Changed);
                    Assert.AreEqual(partial, result.Partial);
                    Assert.AreEqual(partial, result.NeedsReview);
                    Assert.AreEqual(!partial && pass == 2, result.FromCache);
                    Assert.AreEqual(partial ? 1 : 0, result.PromptEchoReviews);
                    Assert.AreEqual(partial ? pass * 2 : 1, handler.Inputs.Count);
                    Assert.AreEqual(source, handler.Inputs[0]);
                    if (partial) Assert.AreEqual(source.Replace("\r", "⟦OT_KEEP_0001⟧"), handler.Inputs[pass * 2 - 1]);
                }
            }
        }

        [TestMethod]
        public void CombineIsAssociativeAcrossParagraphStates()
        {
            var states = new[] { ParagraphKind.Clean, ParagraphKind.ModelSame, ParagraphKind.LocalSame,
                ParagraphKind.Skipped, ParagraphKind.Warning, ParagraphKind.Failed };
            for (var position = 0; position < states.Length; position++)
            {
                var order = states.Where(k => k != ParagraphKind.Failed).ToList();
                order.Insert(position, ParagraphKind.Failed);
                var items = order.Select((k, i) =>
                {
                    var source = k == ParagraphKind.Skipped ? "" : "S" + i;
                    var output = k == ParagraphKind.Clean ? "译" : k == ParagraphKind.Warning ? "待查" : source;
                    return new TranslationResult(new[] { new ParagraphState(i, "", source, output, k,
                        echoes: k == ParagraphKind.Failed ? 1 : 0) });
                }).ToList();
                TranslationResult Join(List<TranslationResult> entries) =>
                    FormattedText.Combine(string.Join("\r", entries.Select(r => r.Text)), entries);
                var left = items.Aggregate((a, b) => Join(new List<TranslationResult> { a, b }));
                var right = items.AsEnumerable().Reverse().Aggregate((a, b) => Join(new List<TranslationResult> { b, a }));
                foreach (var result in new[] { left, right, Join(items) })
                {
                    Assert.AreEqual(string.Join("\r", items.Select(r => r.Text)), result.Text);
                    Assert.AreEqual("译\r待查", result.BilingualText);
                    Assert.IsTrue(result.Changed && result.NeedsReview && result.Partial);
                    Assert.AreEqual(1, result.PromptEchoReviews);
                    CollectionAssert.AreEqual(order, result.Paragraphs.Select(p => p.Kind).ToArray());
                    Assert.IsFalse(result.FromCache);
                }
            }
        }

        [TestMethod]
        public async Task AlignedProtectionFailureIsLocalToItsOwner()
        {
            var settings = Settings(source: "简体中文");
            settings.TargetLanguage = "英语";
            var handler = new Handler(settings.Provider, (_, call) => call % 2 == 1 ? "Lost." :
                "Start ⟦OT_KEEP_0001⟧.⟦OT_KEEP_0002⟧Stop SDK.");
            using (var client = new TranslationClient(handler))
            {
                for (var pass = 1; pass <= 2; pass++)
                {
                    var result = await client.TranslateDetailedAsync("用API启动\r用SDK停止", settings, CancellationToken.None);
                    Assert.AreEqual("Start API.\r用SDK停止", result.Text);
                    Assert.AreEqual("Start API.", result.BilingualText);
                    CollectionAssert.AreEqual(new[] { ParagraphKind.Clean, ParagraphKind.Failed },
                        result.Paragraphs.Select(p => p.Kind).ToArray());
                    Assert.IsTrue(result.Partial && result.NeedsReview);
                    Assert.IsFalse(result.FromCache);
                    Assert.AreEqual(0, result.PromptEchoReviews);
                    Assert.AreEqual(2 * pass, handler.Inputs.Count);
                    Assert.AreEqual("用⟦OT_KEEP_0001⟧启动⟦OT_KEEP_0002⟧用⟦OT_KEEP_0003⟧停止", handler.Inputs.Last());
                }
            }
        }
    }
}
