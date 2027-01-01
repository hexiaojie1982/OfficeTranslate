using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using OfficeTranslate.Core;
using System.Runtime.InteropServices;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace OfficeTranslate.Tests
{
    [TestClass]
    public class WordShapeTextSelectionTests
    {
        // Strict Office interface doubles exercise the actual compiled Word
        // collector and the same writeback method used by TranslateAsync.
        private sealed class OfficeProxy : RealProxy
        {
            private readonly Func<IMethodCallMessage, object?> _call;
            public OfficeProxy(Type type, Func<IMethodCallMessage, object?> call) : base(type) => _call = call;
            public override IMessage Invoke(IMessage message)
            {
                var call = (IMethodCallMessage)message;
                try { return new ReturnMessage(_call(call), null, 0, call.LogicalCallContext, call); }
                catch (Exception ex) { return new ReturnMessage(ex, call); }
            }
        }

        private static readonly Type Service = LoadService();
        private static readonly Assembly Interop = Service.GetField("_word", BindingFlags.Instance | BindingFlags.NonPublic)!.FieldType.Assembly;
        private static Type OfficeType(string name) => Interop.GetType("Microsoft.Office.Interop.Word." + name, true)!;
        private static object Proxy(string type, Func<IMethodCallMessage, object?> call) => new OfficeProxy(OfficeType(type), call).GetTransparentProxy();
        private static object Unexpected(IMethodCallMessage call) => throw new AssertFailedException("Unexpected Office access: " + call.MethodName);
        private static object Collection(string type, params object[] items) => Proxy(type, call =>
            call.MethodName == "GetEnumerator" ? items.GetEnumerator() :
            call.MethodName == "get_Item" ? items[(int)call.Args[0] - 1] : Unexpected(call));

        private sealed class TextRange
        {
            public OfficeUiDispatcher? Ui;
            public object? HeaderCell;
            public string Text;
            public int Start;
            public int End;
            public readonly object Value;
            public object Font;
            public object Paragraph;
            public bool SameStory;
            public bool IsTextFrame;
            public int Writes;
            public int Appends;
            public readonly List<(int End, object Font)> Runs = new List<(int, object)>();
            public readonly List<(int Start, int End, object Font)> Applied = new List<(int, int, object)>();

            private object Segment(int? limit = null)
            {
                int start = 0, end = limit ?? End;
                return Proxy("Range", call =>
                {
                    if (Ui != null)
                    {
                        Assert.IsTrue(Ui.IsUiThread);
                        Assert.AreEqual(ApartmentState.STA, Thread.CurrentThread.GetApartmentState());
                    }
                    switch (call.MethodName)
                    {
                        case "SetRange":
                            start = (int)call.Args[0];
                            end = (int)call.Args[1];
                            return null;
                        case "MoveEnd":
                            end = Runs.Count == 0 ? End : Runs.Find(run => run.End > start).End;
                            return 1;
                        case "Collapse": start = end; return null;
                        case "InsertAfter": Text = Text.Insert(end, (string)call.Args[0]); Appends++; return null;
                        case "get_End": return end;
                        case "get_Start": return start;
                        case "set_End": end = (int)call.Args[0]; return null;
                        case "get_Text": return Text.Substring(start, end - start);
                        case "set_Text":
                            Text = (string)call.Args[0] + Text.Substring(end);
                            Writes++;
                            return null;
                        case "get_Duplicate": return Segment(end);
                        case "get_Font": return Runs.Count == 0 ? Font : Runs.Find(run => run.End > start).Font;
                        case "set_Font":
                            Applied.Add((start, end, call.Args[0]));
                            return null;
                        default: return Unexpected(call);
                    }
                });
            }

            public TextRange(string text)
            {
                Text = text; Start = 0; End = text.Length;
                object? font = null, paragraph = null;
                font = Proxy("Font", call => call.MethodName == "get_Duplicate" ? font : Unexpected(call));
                paragraph = Proxy("ParagraphFormat", call => call.MethodName == "get_Duplicate" ? paragraph : Unexpected(call));
                Font = font; Paragraph = paragraph;
                Value = Proxy("Range", call =>
                {
                    if (Ui != null)
                    {
                        Assert.IsTrue(Ui.IsUiThread);
                        Assert.AreEqual(ApartmentState.STA, Thread.CurrentThread.GetApartmentState());
                    }
                    switch (call.MethodName)
                    {
                        case "get_Text": return Text;
                        case "set_Text":
                            Text = (string)call.Args[0]; Writes++;
                            // Model replacement resetting style: the host must restore it.
                            Font = null!; Paragraph = null!; return null;
                        case "get_Start": return Start;
                        case "get_End": return End;
                        case "set_End": End = (int)call.Args[0]; return null;
                        case "get_Duplicate": return Runs.Count == 0 ? Value : Segment();
                        case "SetRange": return null;
                        case "MoveEnd": return 1;
                        case "get_Characters": return Collection("Characters", Value!);
                        case "get_Font": return Font;
                        case "set_Font": Font = call.Args[0]; return null;
                        case "get_ParagraphFormat": return Paragraph;
                        case "set_ParagraphFormat": Paragraph = call.Args[0]; return null;
                        case "get_Cells": return Collection("Cells", HeaderCell!);
                        case "get_Information": return false;
                        case "get_StoryType": return Enum.Parse(OfficeType("WdStoryType"), IsTextFrame ? "wdTextFrameStory" : "wdMainTextStory");
                        case "InStory": return SameStory;
                        case "Collapse": return null;
                        case "InsertAfter": Text = Text.Substring(0, End) + (string)call.Args[0] + Text.Substring(End); Appends++; return null;
                        default: return Unexpected(call);
                    }
                });
            }
        }

        private static object Shape(TextRange? text, bool unsupported = false) => Proxy("Shape", call =>
        {
            if (unsupported) throw new COMException("No text frame");
            // Type and AlternativeText must never filter text targets, including OCR boxes.
            if (call.MethodName == "get_TextFrame") return Proxy("TextFrame", frame =>
                frame.MethodName == "get_HasText" ? (text == null ? 0 : -1) :
                frame.MethodName == "get_TextRange" ? text!.Value : Unexpected(frame));
            return Unexpected(call);
        });

        private static object CreateService(TextRange body, bool shapeSelection, object[]? shapes)
        {
            var selection = Proxy("Selection", call =>
            {
                if (call.MethodName == "get_Range") return body.Value;
                if (call.MethodName == "get_Type") return Enum.Parse(OfficeType("WdSelectionType"), shapeSelection ? "wdSelectionShape" : "wdSelectionNormal");
                if (call.MethodName == "get_ShapeRange")
                {
                    if (shapes == null) throw new COMException("No selected shapes");
                    return Collection("ShapeRange", shapes);
                }
                return Unexpected(call);
            });
            var application = Proxy("Application", call => call.MethodName == "get_Selection" ? selection : Unexpected(call));
            return Service.GetConstructor(new[] { OfficeType("Application") })!.Invoke(new[] { application });
        }
        private static IList Read(object service) => (IList)Service.GetMethod("ReadSelection", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(service, null)!;
        private static string Source(object target) => (string)target.GetType().GetProperty("Text")!.GetValue(target)!;
        private static void Write(object target, string translated, bool bilingual = false) =>
            WriteResult(target, TranslationResult.Translated(translated), bilingual);

        private static void WriteResult(object target, TranslationResult result, bool bilingual = false) =>
            Service.GetMethod("WriteTarget", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, new[] { target, result, (object)bilingual });

        private static async Task TranslateRuns(object target, params string[] translations)
        {
            var content = (FormattedText)target.GetType().GetProperty("Content")!.GetValue(target)!;
            var index = 0;
            var result = await content.TranslateAsync((text, token) =>
            {
                Assert.AreEqual(Source(target), text);
                index++;
                return Task.FromResult(TranslationResult.Translated(string.Concat(translations)));
            }, CancellationToken.None);
            Assert.AreEqual(1, index);
            WriteResult(target, result);
        }
        private static Type LoadService()
        {
            var configuration = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory).Parent!.Name;
            var path = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
                "../../../../../src/OfficeTranslate.WordAddIn/bin/" + configuration + "/net48/OfficeTranslate.WordAddIn.dll"));
            return Assembly.LoadFrom(path).GetType("OfficeTranslate.WordAddIn.WordTranslationService", true)!;
        }

        [DataTestMethod]
        [DataRow("Check the seal (before shipping).", "检查密封件。", false)]
        [DataRow("Inspect the pipe [after cooling].", "检查管道。", false)]
        [DataRow("Label the box（for export）.", "给箱子贴标签。", false)]
        [DataRow("Check the seal (before shipping).", "检查密封件（发货前）。", true)]
        [DataRow("Inspect the pipe [after cooling].", "检查管道【冷却后】。", true)]
        [DataRow("Label the box（for export）.", "给箱子贴标签（出口用）。", true)]
        public async Task WordBracketContent(string source, string reply, bool accepted)
        {
            var settings = PromptEchoTests.Settings();
            var handler = new PromptEchoTests.Handler { Reply = _ => reply };
            using var client = new TranslationClient(handler);
            for (var pass = 1; pass <= 2; pass++)
            {
                var range = new TextRange(source);
                var target = Read(CreateService(range, false, null))[0]!;
                var result = await client.TranslateDetailedAsync(Source(target), settings, CancellationToken.None);
                WriteResult(target, result);
                Assert.AreEqual(accepted ? reply : source, range.Text);
                Assert.AreEqual(accepted ? 1 : 0, range.Writes);
                Assert.AreEqual(accepted, result.Changed);
                Assert.AreEqual(!accepted, result.NeedsReview);
                Assert.AreEqual(accepted ? reply : "", result.BilingualText);
                Assert.AreEqual(accepted && pass == 2, result.FromCache);
                Assert.AreEqual(accepted ? 1 : pass * 2, handler.Inputs.Count);
            }
        }

        [TestMethod]
        public void SelectedTextBox_WithEmptySelectionRange_ReadsAndWritesShapePreservingBaseFormat()
        {
            var body = new TextRange(""); var box = new TextRange("OCR source text.\r");
            var font = box.Font; var paragraph = box.Paragraph;
            var targets = Read(CreateService(body, true, new[] { Shape(box) }));
            Assert.AreEqual(1, targets.Count); Assert.AreEqual("OCR source text.", Source(targets[0]!));
            Write(targets[0]!, "识别文字的译文。");
            Assert.AreEqual("识别文字的译文。", box.Text); Assert.AreEqual(1, box.Writes);
            Assert.AreSame(font, box.Font); Assert.AreSame(paragraph, box.Paragraph);
            Assert.AreEqual(0, body.Writes);
        }

        [TestMethod]
        public void ShapeSelection_DoesNotTranslateUnselectedAnchorText()
        {
            var body = new TextRange("Unselected anchor paragraph.");
            var targets = Read(CreateService(body, true, new[] { Shape(new TextRange("Selected box.")) }));
            Assert.AreEqual(1, targets.Count); Assert.AreEqual("Selected box.", Source(targets[0]!));
            Write(targets[0]!, "文本框译文。"); Assert.AreEqual(0, body.Writes);
        }

        [TestMethod]
        public void MultipleSelectedTextShapes_IgnoreEmptyAndUnsupportedShapes_WriteToTheirOwnFrames()
        {
            var first = new TextRange("First shape."); var second = new TextRange("Second shape.");
            var targets = Read(CreateService(new TextRange(""), true, new[] {
                Shape(null), Shape(first), Shape(null, true), Shape(new TextRange(" \r")), Shape(second) }));
            Assert.AreEqual(2, targets.Count);
            Write(targets[0]!, "第一个。"); Write(targets[1]!, "第二个。");
            Assert.AreEqual("第一个。", first.Text); Assert.AreEqual("第二个。", second.Text);
        }

        [TestMethod]
        public void MixedBodyAndSelectedShape_BothTranslateAndWriteToCorrectTargets()
        {
            var body = new TextRange("Body sentence.\r"); var box = new TextRange("Shape sentence.\r");
            var targets = Read(CreateService(body, false, new[] { Shape(box) }));
            Assert.AreEqual(2, targets.Count);
            Assert.AreEqual("Body sentence.", Source(targets[0]!)); Assert.AreEqual("Shape sentence.", Source(targets[1]!));
            Write(targets[0]!, "正文译文。"); Write(targets[1]!, "文本框译文。");
            Assert.AreEqual("正文译文。", body.Text); Assert.AreEqual("文本框译文。", box.Text);
        }

        [TestMethod]
        public void OrdinaryBodySelection_WithoutShapeRange_KeepsExistingWriteback()
        {
            var body = new TextRange("Selected body.");
            var targets = Read(CreateService(body, false, null));
            Assert.AreEqual(1, targets.Count); Write(targets[0]!, "正文译文。");
            Assert.AreEqual("正文译文。", body.Text);
        }

        [DataTestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public async Task MixedRuns_RestoreEachCompleteFontAtTranslatedBoundaries(bool shapeSelection)
        {
            var range = new TextRange("A😀cdEFGH\r");
            var red = RunFont(255, 18f, -1, 0, 0, "Arial");
            var blue = RunFont(16711680, 12f, 0, -1, 1, "Calibri");
            var green = RunFont(32768, 14f, -1, -1, 0, "Times New Roman");
            range.Runs.Add((3, red));
            range.Runs.Add((5, blue));
            range.Runs.Add((9, green));
            var targets = Read(CreateService(shapeSelection ? new TextRange("") : range,
                shapeSelection, shapeSelection ? new[] { Shape(range) } : null));

            await TranslateRuns(targets[0]!, "甲😀", "乙丙丁戊己", "庚辛壬");

            Assert.AreEqual(1, range.Writes);
            Assert.AreEqual("甲😀乙丙丁戊己庚辛壬" + (shapeSelection ? "" : "\r"), range.Text);
            Assert.AreEqual(3, range.Applied.Count);
            Assert.AreEqual((0, 3), (range.Applied[0].Start, range.Applied[0].End));
            Assert.AreSame(red, range.Applied[0].Font);
            Assert.AreEqual((3, 6), (range.Applied[1].Start, range.Applied[1].End));
            Assert.AreSame(blue, range.Applied[1].Font);
            Assert.AreEqual((6, 11), (range.Applied[2].Start, range.Applied[2].End));
            Assert.AreSame(green, range.Applied[2].Font);
        }

        [DataTestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public async Task BilingualAppendUsesLiveEndAndFailureWritesNothing(bool shape)
        {
            var range = new TextRange("AA-17 ready.\r");
            var first = RunFont(255, 18f, -1, 0, 0, "Arial");
            var last = RunFont(0, 12f, 0, 0, 0, "Calibri");
            range.Runs.Add((5, first));
            range.Runs.Add((12, last));
            var target = Read(CreateService(shape ? new TextRange("") : range, shape, shape ? new[] { Shape(range) } : null))[0]!;
            var content = (FormattedText)target.GetType().GetProperty("Content")!.GetValue(target)!;
            WriteResult(target, TranslationResult.Unchanged(content.Text), true);
            Assert.AreEqual(0, range.Appends + range.Writes);
            var result = await content.TranslateAsync((text, token) =>
                Task.FromResult(TranslationResult.Translated("就绪 AA-17")), CancellationToken.None);
            WriteResult(target, result, true);
            Assert.AreEqual(1, range.Appends);
            Assert.AreEqual(0, range.Writes);
            Assert.AreEqual("AA-17 ready.\r就绪 AA-17\r", range.Text);
            Assert.AreEqual(2, range.Applied.Count);
            Assert.AreEqual((13, 16), (range.Applied[0].Start, range.Applied[0].End));
            Assert.AreSame(last, range.Applied[0].Font);
            Assert.AreEqual((16, 21), (range.Applied[1].Start, range.Applied[1].End));
            Assert.AreSame(first, range.Applied[1].Font);
        }

        [DataTestMethod]
        [DataRow(false, false)]
        [DataRow(false, true)]
        [DataRow(true, false)]
        [DataRow(true, true)]
        public async Task WordMixedFontsReachWriteTarget(bool shape, bool bilingual)
        {
            using (var pump = OfficeUiDispatcherTests.StartPumpingSta())
            {
                var ui = pump.Dispatcher;
                await HostWritebackTests.Exercise(bilingual, async (client, settings, source, first, last, body, write) =>
                {
                    var range = new TextRange(source) { Ui = ui };
                    var reverse = first == 16711680;
                    var red = RunFont(first, reverse ? 12f : 18f, reverse ? 0 : -1, reverse ? -1 : 0, reverse ? 0 : 1,
                        reverse ? "Calibri" : "Arial");
                    var blue = RunFont(last, reverse ? 18f : 12f, reverse ? -1 : 0, reverse ? 0 : -1, reverse ? 1 : 0,
                        reverse ? "Arial" : "Calibri");
                    range.Runs.Add((5, red));
                    range.Runs.Add((source.Length, blue));
                    var target = await ui.InvokeAsync(() => Read(CreateService(shape ? new TextRange("") : range,
                        shape, shape ? new[] { Shape(range) } : null))[0]!);
                    var content = (FormattedText)target.GetType().GetProperty("Content")!.GetValue(target)!;
                    var summary = new TranslationTaskSummary(1);
                    var item = new WordTextTarget(content, result => WriteResult(target, result, bilingual));
                    await WordTextTranslation.RunAsync(new[] { item }, settings, summary, 0,
                        (text, token) => client.TranslateDetailedAsync(text, settings, token),
                        CancellationToken.None, _ => { }, ui, (key, n, total) => key);
                    var prefix = bilingual && write ? source + "\r" : "";
                    Assert.AreEqual(prefix + body, range.Text);
                    Assert.AreEqual(write && !bilingual ? 1 : 0, range.Writes);
                    Assert.AreEqual(write && bilingual ? 1 : 0, range.Appends);
                    var spans = new List<(int, int, object)>();
                    if (write)
                    {
                        var offset = prefix.Length;
                        var anchor = body == "A AA-17" ? 2 : 3;
                        spans.Add((offset, offset + anchor, blue));
                        spans.Add((offset + anchor, offset + anchor + 5, red));
                        if (body.Length > 8) spans.Add((offset + 8, offset + body.Length, blue));
                    }
                    Assert.AreEqual(spans.Count, range.Applied.Count);
                    for (var i = 0; i < spans.Count; i++)
                    {
                        Assert.AreEqual((spans[i].Item1, spans[i].Item2), (range.Applied[i].Start, range.Applied[i].End));
                        Assert.AreSame(spans[i].Item3, range.Applied[i].Font);
                    }
                    Assert.AreSame(red, range.Runs[0].Font);
                    Assert.AreSame(blue, range.Runs[1].Font);
                    return summary;
                });
            }
        }

        [DataTestMethod]
        [DataRow("adjacent")]
        [DataRow("gap")]
        [DataRow("row")]
        public async Task WordHeadingRowsUsePhysicalTableCoordinates(string scenario)
        {
            using (var pump = OfficeUiDispatcherTests.StartPumpingSta())
            {
                var ui = pump.Dispatcher;
                var ranges = new[] { new TextRange("First\r\a"), new TextRange("Last\r\a") };
                var targets = await ui.InvokeAsync(() =>
                {
                    var table = Proxy("Table", c => c.MethodName == "get_Range" ?
                        Proxy("Range", r => r.MethodName == "get_Start" ? 80 : Unexpected(r)) : Unexpected(c));
                    var row = Proxy("Row", c => c.MethodName == "get_HeadingFormat" ? -1 : Unexpected(c));
                    var read = Service.GetMethod("ToTarget", BindingFlags.Static | BindingFlags.NonPublic)!;
                    return ranges.Select((range, i) =>
                    {
                        range.Ui = ui;
                        var full = Proxy("Range", c => c.MethodName switch
                        {
                            "get_Start" => range.Start,
                            "get_End" => range.End,
                            "get_Rows" => Collection("Rows", row),
                            "get_Tables" => Collection("Tables", table),
                            _ => Unexpected(c)
                        });
                        range.HeaderCell = Proxy("Cell", c => c.MethodName switch
                        {
                            "get_Range" => full,
                            "get_RowIndex" => scenario == "row" ? i + 1 : 1,
                            "get_ColumnIndex" => scenario == "row" ? 1 : i == 0 ? 1 : scenario == "gap" ? 3 : 2,
                            _ => Unexpected(c)
                        });
                        var target = read.Invoke(null, new[] { range.Value })!;
                        var content = (FormattedText)target.GetType().GetProperty("Content")!.GetValue(target)!;
                        var header = (HeaderPosition)target.GetType().GetProperty("Header")!.GetValue(target)!;
                        return new WordTextTarget(content, result => WriteResult(target, result), header);
                    }).ToArray();
                });
                var handler = new PromptEchoTests.Handler();
                handler.Reply = _ => handler.Inputs.Last().Contains("OT_SEG") ? "首项⟦OT_SEG_01⟧末项" :
                    handler.Inputs.Last() == "First" ? "首项" : "末项";
                var settings = PromptEchoTests.Settings();
                settings.MaxParallelTextBlocks = 1;
                using (var client = new TranslationClient(handler))
                {
                    var context = new TranslationClient.ContextTranslator(client, settings);
                    await WordTextTranslation.RunAsync(targets, settings, new TranslationTaskSummary(2), 0,
                        (text, token) => client.TranslateDetailedAsync(text, settings, token),
                        CancellationToken.None, _ => { }, ui, (key, n, total) => key, context);
                }
                CollectionAssert.AreEqual(scenario == "adjacent" ? new[] { "First\n⟦OT_SEG_01⟧\nLast" } :
                    new[] { "First", "Last" }, handler.Inputs);
                CollectionAssert.AreEqual(new[] { "首项", "末项" }, ranges.Select(r => r.Text).ToArray());
                Assert.IsTrue(ranges.All(r => r.Writes == 1));
            }
        }

        [TestMethod]
        public async Task ShortTranslation_UsesExactRunLengths()
        {
            var range = new TextRange("A long sentence!");
            var first = RunFont(255, 18f, -1, 0, 0, "Arial");
            var last = RunFont(0, 12f, 0, 0, 0, "Calibri");
            range.Runs.Add((1, first));
            range.Runs.Add((range.Text.Length, last));
            var targets = Read(CreateService(range, false, null));

            await TranslateRuns(targets[0]!, "好", "！");

            Assert.AreEqual(1, range.Applied.Count);
            Assert.AreEqual((0, 2), (range.Applied[0].Start, range.Applied[0].End));
            Assert.AreSame(last, range.Applied[0].Font);
        }

        private static object RunFont(int color, float size, int bold, int italic, int underline, string name)
        {
            object? font = null;
            font = Proxy("Font", call => call.MethodName switch
            {
                "get_Duplicate" => font,
                "get_Color" => Enum.ToObject(OfficeType("WdColor"), color),
                "get_Size" => size,
                "get_Bold" => bold,
                "get_Italic" => italic,
                "get_Underline" => Enum.ToObject(OfficeType("WdUnderline"), underline),
                "get_Name" => name,
                _ => Unexpected(call)
            });
            return font;
        }

        [DataTestMethod]
        [DataRow("")]
        [DataRow(" \r")]
        [DataRow("\uFFFC\r")]
        public void SelectedShapesWithoutTranslatableText_ReturnEmpty(string text)
        {
            Assert.AreEqual(0, Read(CreateService(new TextRange(""), true, new[] { Shape(new TextRange(text)), Shape(null) })).Count);
        }

        [TestMethod]
        public void SelectedTextInsideBox_DoesNotAlsoTranslateWholeFrame()
        {
            var selected = new TextRange("Selected words") { IsTextFrame = true, SameStory = true };
            var box = new TextRange("Selected words and unselected remainder.");
            var targets = Read(CreateService(selected, false, new[] { Shape(box) }));
            Assert.AreEqual(1, targets.Count); Assert.AreEqual("Selected words", Source(targets[0]!));
        }

        [DataTestMethod]
        [DataRow(true)]
        [DataRow(false)]
        public void BilingualMode_AppendsTranslationInsideCorrectTarget(bool shapeSelection)
        {
            var body = new TextRange(shapeSelection ? "" : "Original sentence.\r");
            var box = new TextRange("Original sentence.\r");
            var range = shapeSelection ? box : body; var font = range.Font;
            var targets = Read(CreateService(body, shapeSelection, shapeSelection ? new[] { Shape(box) } : null));
            Write(targets[0]!, "译文。", true);
            Assert.AreEqual("Original sentence.\r译文。\r", range.Text);
            Assert.AreEqual(0, range.Writes); Assert.AreEqual(1, range.Appends); Assert.AreSame(font, range.Font);
        }
    }
}
