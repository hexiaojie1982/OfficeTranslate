using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeTranslate.Core;
using OfficeTranslate.WordAddIn;

namespace OfficeTranslate.Tests
{
    [TestClass]
    public sealed class FunctionParameterTests
    {
        private static readonly JavaScriptSerializer Json = new JavaScriptSerializer();
        private static readonly CancellationToken Token = CancellationToken.None;
        private static TranslationSettings Settings(bool enabled) => new TranslationSettings {
            Provider = ProviderKind.OpenAiCompatible, Model = "qwen4", SourceLanguage = "自动检测",
            BaseUrl = "http://localhost:8000/v1", FunctionParametersEnabled = enabled
        };

        [DataTestMethod]
        [DataRow("new", null, true)]
        [DataRow("missing", null, true)]
        [DataRow("empty", "", true)]
        [DataRow("whitespace", " \t\r\n", true)]
        [DataRow("legacy without switch", @"{""Model"":""old"",""SourceLanguage"":""英语"",""TargetLanguage"":""日语"",""BilingualMode"":true}", true)]
        [DataRow("saved off", @"{""Model"":""old"",""SourceLanguage"":""自动检测"",""TargetLanguage"":""英语"",""FunctionParametersEnabled"":false}", false)]
        [DataRow("saved on", @"{""Model"":""old"",""SourceLanguage"":""英语"",""TargetLanguage"":""日语"",""FunctionParametersEnabled"":true}", true)]
        public void SessionDefaultsAndSavedFunctionParameters(string scenario, string? raw, bool expectedEnabled)
        {
            var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".json");
            try
            {
                if (raw != null) File.WriteAllText(path, raw, Encoding.UTF8);
                var settings = scenario == "new" ? new TranslationSettings() : new SettingsStore(path).Load();

                Assert.AreEqual("韩语", settings.SourceLanguage);
                Assert.AreEqual("简体中文", settings.TargetLanguage);
                Assert.IsFalse(settings.BilingualMode);
                Assert.AreEqual(expectedEnabled, settings.FunctionParametersEnabled);
                if (!string.IsNullOrWhiteSpace(raw)) Assert.AreEqual("old", settings.Model);
            }
            finally
            {
                File.Delete(path);
            }
        }

        private sealed class Recorder : HttpMessageHandler
        {
            public readonly List<byte[]> Bodies = new List<byte[]>();
            public bool RejectFirst;
            public bool RejectStream;
            protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
            {
                if (request.Method == HttpMethod.Get)
                {
                    Assert.AreEqual("/v1/models", request.RequestUri!.AbsolutePath);
                    Assert.IsNull(request.Content);
                    return new HttpResponseMessage { Content = new StringContent("{\"data\":[{\"id\":\"qwen4\"}]}") };
                }
                var bytes = await request.Content!.ReadAsByteArrayAsync();
                Bodies.Add(bytes);
                if (RejectFirst && Bodies.Count == 1)
                    return new HttpResponseMessage(HttpStatusCode.BadRequest) { Content = new StringContent("unsupported response_format") };
                var body = Encoding.UTF8.GetString(bytes);
                if (RejectStream && body.Contains("\"stream\":true"))
                    return new HttpResponseMessage { Content = new StringContent("{}") };
                var answer = body.Contains("image_url") ? "{\"regions\":[]}" : "中文";
                return new HttpResponseMessage {
                    Content = new StringContent(Json.Serialize(new { choices = new[] { new { message = new { content = answer } } } }))
                };
            }
        }

        private static Dictionary<string, object> Parse(byte[] bytes) =>
            Json.Deserialize<Dictionary<string, object>>(Encoding.UTF8.GetString(bytes));

        private static void CheckGroup(byte[] bytes, decimal temperature, string effort, bool preserve = false)
        {
            var body = Parse(bytes);
            Assert.AreEqual(temperature, Convert.ToDecimal(body["temperature"]));
            var extra = (Dictionary<string, object>)body["extra_body"];
            Assert.AreEqual(1, extra.Count);
            var kwargs = (Dictionary<string, object>)extra["chat_template_kwargs"];
            Assert.AreEqual(2, kwargs.Count);
            Assert.AreEqual(effort, kwargs["reasoning_effort"]);
            Assert.AreEqual(preserve, kwargs["preserve_thinking"]);
        }

        [TestMethod]
        public async Task Disabled_UsesLegacyRequestBytesEvenWithCustomValues()
        {
            var settings = Settings(false);
            settings.ChatParameters.ReasoningEffort = "high";
            settings.TranslationParameters.Temperature = 1.2m;
            settings.OcrParameters.PreserveThinking = true;
            var handler = new Recorder();
            using (var client = new TranslationClient(handler))
            {
                await client.TranslateAsync("Hello", settings, Token);
                await client.ChatAsync(new[] { new ChatMessage("user", "Hello") }, settings, 512, _ => { }, Token);
                await client.RecognizeImageAsync(new byte[] { 1, 2, 3 }, settings, Token);
                await client.TranslateImageAsync(new byte[] { 1, 2, 3 }, settings, Token);
            }
            // Verify the exact request bytes, including the locally resolved language pair.
            CollectionAssert.AreEqual(Encoding.UTF8.GetBytes(
                @"{""model"":""qwen4"",""temperature"":0.1,""max_tokens"":256,""messages"":[{""role"":""system"",""content"":""你是专业翻译。将输入中的英语内容翻译成简体中文。按目标语言自然调整语序，保留换行和编号、型号、数字、单位、网址和代码。技术缩写和标识符保留完整拼写，不展开斜杠两侧的字母。只输出一个最合适的译文。单词也只给译文，不列备选，不附原词、箭头或释义。""},{""role"":""user"",""content"":""Hello""}]}"), handler.Bodies[0]);
            CollectionAssert.AreEqual(Encoding.UTF8.GetBytes(
                @"{""model"":""qwen4"",""messages"":[{""role"":""user"",""content"":""Hello""}],""stream"":true,""temperature"":0.2,""max_tokens"":512}"), handler.Bodies[1]);
            foreach (var bytes in handler.Bodies.Skip(2))
            {
                var messages = Parse(bytes)["messages"];
                var expected = Json.Serialize(new { model = "qwen4", temperature = 0.1, max_tokens = 8192,
                    response_format = new { type = "json_object" }, messages });
                CollectionAssert.AreEqual(Encoding.UTF8.GetBytes(expected), bytes);
            }
        }

        [TestMethod]
        public async Task Enabled_SeparatesTextImageAndOcrAndKeepsStructuredOutput()
        {
            var settings = Settings(true);
            var handler = new Recorder();
            using (var client = new TranslationClient(handler))
            {
                await client.TranslateAsync("Hello", settings, Token);
                await client.RecognizeImageAsync(new byte[] { 1, 2, 3 }, settings, Token);
                await client.TranslateImageAsync(new byte[] { 1, 2, 3 }, settings, Token);
                CollectionAssert.AreEqual(new[] { "qwen4" }, (await client.GetModelsAsync(settings, Token)).ToArray());
            }
            CheckGroup(handler.Bodies[0], 0.3m, "off");
            CheckGroup(handler.Bodies[1], 0m, "off");
            CheckGroup(handler.Bodies[2], 0.3m, "off");
            foreach (var bytes in handler.Bodies.Skip(1))
                Assert.AreEqual("json_object", ((Dictionary<string, object>)Parse(bytes)["response_format"])["type"]);
        }

        [DataTestMethod]
        [DataRow(ChatMode.Question)]
        [DataRow(ChatMode.Rewrite)]
        [DataRow(ChatMode.Summarize)]
        [DataRow(ChatMode.Translate)]
        public async Task Chat_UsesModeForStreamingAndRecovery(ChatMode mode)
        {
            var settings = Settings(true);
            var handler = new Recorder { RejectStream = true };
            using (var client = new TranslationClient(handler))
            {
                var messages = new[] { new ChatMessage("user", "Hello") };
                await client.ChatAsync(messages, settings, 512, _ => { }, Token, mode);
                settings.ChatParameters.ReasoningEffort = "high";
                settings.ChatParameters.Temperature = 0.85m;
                settings.ChatParameters.PreserveThinking = false;
                await client.ChatAsync(messages, settings, 512, _ => { }, Token, mode);
            }
            Assert.AreEqual(4, handler.Bodies.Count);
            for (var i = 0; i < handler.Bodies.Count; i++)
            {
                Assert.AreEqual(i % 2 == 0, Parse(handler.Bodies[i])["stream"]);
                if (mode == ChatMode.Translate) CheckGroup(handler.Bodies[i], 0.3m, "off");
                else if (i < 2) CheckGroup(handler.Bodies[i], 0.7m, "low", true);
                else CheckGroup(handler.Bodies[i], 0.85m, "high");
            }
        }

        [TestMethod]
        public async Task Ocr_FormatFallbackKeepsParameters()
        {
            var handler = new Recorder { RejectFirst = true };
            var settings = Settings(true);
            settings.OcrParameters.Temperature = 0.15m;
            using (var client = new TranslationClient(handler))
                await client.RecognizeImageAsync(new byte[] { 4, 5, 6 }, settings, Token);
            Assert.IsTrue(Parse(handler.Bodies[0]).ContainsKey("response_format"));
            Assert.IsFalse(Parse(handler.Bodies[1]).ContainsKey("response_format"));
            foreach (var bytes in handler.Bodies) CheckGroup(bytes, 0.15m, "off");
        }

        [TestMethod]
        public void CacheKeys_OnlyTrackActiveParametersForTheirFunction()
        {
            var settings = Settings(false);
            var image = new byte[] { 1 };
            var original = TranslationSessionCache.CreateKey(settings, "text");
            var ocr = OcrSessionCache.CreateKey(settings, image);
            settings.TranslationParameters.Temperature = 1;
            Assert.AreEqual(original, TranslationSessionCache.CreateKey(settings, "text"));
            settings.FunctionParametersEnabled = true;
            var active = TranslationSessionCache.CreateKey(settings, "text");
            Assert.AreNotEqual(original, active);
            Assert.AreNotEqual(ocr, OcrSessionCache.CreateKey(settings, image));
            settings.OcrParameters.Temperature = 1;
            Assert.AreEqual(active, TranslationSessionCache.CreateKey(settings, "text"));
            settings.TranslationParameters.ReasoningEffort = "high";
            Assert.AreNotEqual(active, TranslationSessionCache.CreateKey(settings, "text"));
        }

        private static void AssertDefaults(TranslationSettings settings)
        {
            Assert.IsTrue(settings.FunctionParametersEnabled);
            Assert.AreEqual(0.3m, settings.TranslationParameters.Temperature);
            Assert.AreEqual("off", settings.TranslationParameters.ReasoningEffort);
            Assert.IsFalse(settings.TranslationParameters.PreserveThinking);
            Assert.AreEqual(0.7m, settings.ChatParameters.Temperature);
            Assert.AreEqual("low", settings.ChatParameters.ReasoningEffort);
            Assert.IsTrue(settings.ChatParameters.PreserveThinking);
            Assert.AreEqual(0m, settings.OcrParameters.Temperature);
            Assert.AreEqual("off", settings.OcrParameters.ReasoningEffort);
            Assert.IsFalse(settings.OcrParameters.PreserveThinking);
        }

        [DataTestMethod]
        [DataRow("Word", "zh-CN")]
        [DataRow("Excel", "en")]
        [DataRow("PowerPoint", "ja")]
        public void Settings_LegacyDefaultsAndSaveRoundTrip(string host, string language)
        {
            DocumentChatHostTests.Sta(() =>
            {
                var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".json");
                var store = new SettingsStore();
                const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
                typeof(SettingsStore).GetField("_path", hidden)!.SetValue(store, path);
                try
                {
                    AssertDefaults(store.Load());
                    File.WriteAllText(path, Json.Serialize(new { UiLanguage = language, Glossary = "a=b", Model = "old" }));
                    AssertDefaults(store.Load());
                    var type = DocumentChatHostTests.Host(host).GetType("OfficeTranslate.WordAddIn.SettingsForm", true)!;
                    using (var form = (Form)Activator.CreateInstance(type, store)!)
                    {
                        var tabs = form.Controls[0].Controls.OfType<TabControl>().Single();
                        var page = tabs.TabPages[1];
                        Assert.AreEqual(UiText.Get(language, "FunctionParameters"), page.Text);
                        var layout = page.Controls.OfType<TableLayoutPanel>().Single();
                        var toggle = layout.Controls.OfType<CheckBox>().Single();
                        var groups = layout.Controls.OfType<TableLayoutPanel>().Single();
                        Assert.IsTrue(toggle.Checked);
                        Assert.IsTrue(groups.Enabled);
                        Assert.IsFalse(((CheckBox)groups.GetControlFromPosition(3, 1)!).Checked);
                        Assert.IsTrue(((CheckBox)groups.GetControlFromPosition(3, 2)!).Checked);
                        Assert.IsFalse(((CheckBox)groups.GetControlFromPosition(3, 3)!).Checked);
                        toggle.Checked = false;
                        Assert.IsFalse(groups.Enabled);
                        toggle.Checked = true;
                        Assert.IsTrue(groups.Enabled);
                        ((NumericUpDown)groups.GetControlFromPosition(1, 1)!).Value = 0.45m;
                        ((ComboBox)groups.GetControlFromPosition(2, 2)!).SelectedItem = "high";
                        ((CheckBox)groups.GetControlFromPosition(3, 3)!).Checked = true;
                        AssertDefaults(store.Load());
                        type.GetMethod("SaveClicked", hidden)!.Invoke(form, new object[] { form, EventArgs.Empty });
                    }
                    var saved = store.Load();
                    Assert.IsTrue(saved.FunctionParametersEnabled);
                    Assert.AreEqual(0.45m, saved.TranslationParameters.Temperature);
                    Assert.AreEqual("high", saved.ChatParameters.ReasoningEffort);
                    Assert.IsTrue(saved.OcrParameters.PreserveThinking);
                    Assert.AreEqual("a=b", saved.Glossary);
                    Assert.AreEqual("old", saved.Model);

                    saved.FunctionParametersEnabled = false;
                    saved.ChatParameters.PreserveThinking = false;
                    store.Save(saved);
                    var disabled = store.Load();
                    Assert.IsFalse(disabled.FunctionParametersEnabled);
                    Assert.IsFalse(disabled.ChatParameters.PreserveThinking);
                }
                finally { File.Delete(path); }
            });
        }
    }
}
