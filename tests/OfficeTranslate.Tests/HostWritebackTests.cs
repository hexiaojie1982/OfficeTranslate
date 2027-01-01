using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeTranslate.Core;

namespace OfficeTranslate.Tests
{
    [TestClass]
    public class HostWritebackTests
    {
        private const BindingFlags Private = BindingFlags.Static | BindingFlags.NonPublic;
        private static Type Service(string host) => DocumentChatHostTests.Host(host)
            .GetType($"OfficeTranslate.{host}AddIn.{host}TranslationService", true)!;

        // Check every COM access, including the nested font and color objects.
        private sealed class OfficeProxy : RealProxy
        {
            private readonly OfficeUiDispatcher _ui;
            private readonly Func<IMethodCallMessage, object?> _invoke;
            public OfficeProxy(Type type, OfficeUiDispatcher ui, Func<IMethodCallMessage, object?> invoke)
                : base(type)
            {
                _ui = ui;
                _invoke = invoke;
            }

            public override IMessage Invoke(IMessage message)
            {
                var call = (IMethodCallMessage)message;
                try
                {
                    Assert.IsTrue(_ui.IsUiThread, call.MethodName);
                    Assert.AreEqual(ApartmentState.STA, Thread.CurrentThread.GetApartmentState());
                    return new ReturnMessage(_invoke(call), null, 0, call.LogicalCallContext, call);
                }
                catch (Exception ex) { return new ReturnMessage(ex, call); }
            }
        }

        private sealed class Host
        {
            private readonly OfficeUiDispatcher _ui;
            private readonly Assembly _interop;
            private readonly string _prefix;
            private readonly Type _service;

            public Host(string host, OfficeUiDispatcher ui)
            {
                _ui = ui;
                _service = Service(host);
                _interop = _service.GetConstructors().Single().GetParameters()[0].ParameterType.Assembly;
                _prefix = "Microsoft.Office.Interop." + host + ".";
            }

            public object OfficeEnum(string name, int value)
            {
                var font = TypeOf("Shape").GetProperty("TextFrame2")!.PropertyType.GetProperty("TextRange")!
                    .PropertyType.GetProperty("Font")!.PropertyType;
                return Enum.ToObject(font.GetProperty(name)!.PropertyType, value);
            }

            private Type TypeOf(string name) => _interop.GetType(_prefix + name, true)!;
            private object Proxy(Type type, Func<IMethodCallMessage, object?> call) =>
                new OfficeProxy(type, _ui, call).GetTransparentProxy();
            private object Proxy(string name, Func<IMethodCallMessage, object?> call) => Proxy(TypeOf(name), call);
            private static Type ReturnType(IMethodCallMessage call) => ((MethodInfo)call.MethodBase).ReturnType;
            private object Child(IMethodCallMessage call, Func<IMethodCallMessage, object?> invoke) =>
                Proxy(ReturnType(call), invoke);
            private static object Unexpected(IMethodCallMessage call) => throw new AssertFailedException(call.MethodName);
            private static object EnumValue(IMethodCallMessage call, string name) => Enum.Parse(ReturnType(call), name);
            private object Collection(IMethodCallMessage call, params object[] items) => Child(call, c =>
                c.MethodName == "GetEnumerator" ? items.GetEnumerator() : Unexpected(c));

            private object Font(IMethodCallMessage call, Buffer buffer, int start, int length, bool excel)
            {
                var color = start < 5 ? buffer.First : buffer.Last;
                var mixed = start < 5 && start + length > 5;
                object? Paint(IMethodCallMessage property)
                {
                    if (property.MethodName == "set_RGB" || property.MethodName == "set_Color")
                    {
                        buffer.Applied.Add((start, start + length, (int)property.Args[0]));
                        return null;
                    }
                    return mixed ? null : color;
                }

                return Child(call, f =>
                {
                    if (f.MethodName == "get_Fill")
                        return Child(f, fill => Child(fill, Paint));
                    if (f.MethodName == "get_Color" || f.MethodName == "set_Color") return Paint(f);
                    if (f.MethodName.StartsWith("set_", StringComparison.Ordinal))
                    {
                        buffer.Properties.Add((start, start + length, f.MethodName.Substring(4), f.Args[0]));
                        return null;
                    }
                    var first = (start < 5) != buffer.ReverseFonts;
                    if (f.MethodName == "get_Name") return first ? "Arial" : "Calibri";
                    if (f.MethodName == "get_Size") return excel ? (object)(first ? 12d : 18d) : first ? 12f : 18f;
                    if (excel)
                    {
                        if (f.MethodName == "get_Underline") return first ? 2 : -4142;
                        return f.MethodName == "get_Italic" ? !first : first;
                    }
                    var value = f.MethodName == "get_UnderlineStyle" ? (first ? 1 : 0) :
                        (f.MethodName == "get_Italic" ? !first : first) ? -1 : 0;
                    return Enum.ToObject(ReturnType(f), value);
                });
            }

            private object Characters(IMethodCallMessage call, Buffer buffer, bool excel)
            {
                var start = (int)call.Args[0] - 1;
                var length = (int)call.Args[1];
                return Child(call, c => c.MethodName == "get_Font" ? Font(c, buffer, start, length, excel) : Unexpected(c));
            }

            private object ShapeRange(IMethodCallMessage call, Buffer buffer) => Child(call, c =>
            {
                if (c.MethodName == "get_Text") return buffer.Text;
                if (c.MethodName == "set_Text") { buffer.Write((string)c.Args[0]); return null; }
                if (c.MethodName == "get_Characters") return Characters(c, buffer, false);
                if (c.MethodName == "get_Runs")
                {
                    var first = (int)c.Args[0] == 1;
                    var start = first ? 0 : Math.Min(5, buffer.Text.Length);
                    var length = first ? Math.Min(5, buffer.Text.Length) : buffer.Text.Length - start;
                    return Child(c, run => run.MethodName == "get_Text" ? buffer.Text.Substring(start, length) :
                        run.MethodName == "get_Font" ? Font(run, buffer, start, length, false) : Unexpected(run));
                }
                return Unexpected(c);
            });

            private object Box(Buffer buffer) => Proxy("Shape", c =>
            {
                if (c.MethodName == "get_Type") return EnumValue(c, "msoTextBox");
                if (c.MethodName == "get_HasTable") return EnumValue(c, "msoFalse");
                if (c.MethodName == "get_HasTextFrame") return EnumValue(c, "msoTrue");
                if (c.MethodName == "get_AlternativeText") return "";
                if (c.MethodName == "get_Tags") return Child(c, tag => tag.MethodName == "get_Item" &&
                    (string)tag.Args[0] == "OfficeTranslateOCR" ? "" : Unexpected(tag));
                if (c.MethodName == "get_TextFrame" || c.MethodName == "get_TextFrame2")
                    return Child(c, frame => frame.MethodName == "get_HasText" ? EnumValue(frame, "msoTrue") :
                        frame.MethodName == "get_TextRange" ? ShapeRange(frame, buffer) : Unexpected(frame));
                return Unexpected(c);
            });

            private object Table(Buffer buffer) => Proxy("Shape", c =>
            {
                if (c.MethodName == "get_Type") return EnumValue(c, "msoTable");
                if (c.MethodName == "get_HasTable") return EnumValue(c, "msoTrue");
                if (c.MethodName != "get_Table") return Unexpected(c);
                return Child(c, table =>
                {
                    if (table.MethodName == "get_FirstRow") return true;
                    if (table.MethodName == "get_Rows" || table.MethodName == "get_Columns")
                        return Child(table, count => count.MethodName == "get_Count" ? 1 : Unexpected(count));
                    if (table.MethodName == "Cell")
                        return Child(table, cell => cell.MethodName == "get_Shape" ? Box(buffer) : Unexpected(cell));
                    return Unexpected(table);
                });
            });

            public object PowerPointTargets(string kind, Buffer buffer)
            {
                var list = Activator.CreateInstance(typeof(List<>).MakeGenericType(_service.GetNestedType("Target", BindingFlags.NonPublic)!))!;
                if (kind == "range")
                {
                    var method = _service.GetMethod("AddRange", Private)!;
                    var type = method.GetParameters()[0].ParameterType;
                    var selection = Proxy("Selection", c => c.MethodName == "get_TextRange2" ? ShapeRange(c, buffer) : Unexpected(c));
                    var range = TypeOf("Selection").GetProperty("TextRange2")!.GetValue(selection);
                    Assert.IsTrue(type.IsInstanceOfType(range));
                    method.Invoke(null, new object[] { range!, list, default(HeaderPosition) });
                }
                else
                    _service.GetMethod("AddShape", Private)!.Invoke(null,
                        new[] { kind == "table" ? Table(buffer) : Box(buffer), list, (object)true });
                Assert.AreEqual(1, ((IList)list).Count);
                return list;
            }

            private object Cell(Buffer buffer) => Proxy("Range", c =>
            {
                if (c.MethodName == "get_Characters") return Characters(c, buffer, true);
                if (c.MethodName == "set_WrapText") { Assert.AreEqual(true, c.Args[0]); return null; }
                if (c.MethodName == "set_Value2")
                {
                    var literal = (string)c.Args[0];
                    Assert.IsTrue(literal.StartsWith("'", StringComparison.Ordinal));
                    buffer.Write(literal.Substring(1));
                    return null;
                }
                return Unexpected(c);
            });

            public List<ExcelTextTarget> ExcelTargets(string kind, Buffer buffer)
            {
                if (kind == "shape")
                {
                    var list = new List<ExcelTextTarget>();
                    _service.GetMethod("AddShape", Private)!.Invoke(null, new object[] { Box(buffer), list, true });
                    return list;
                }
                return Grid(new[,] { { buffer } }, new bool[1, 1], false);
            }

            public List<ExcelTextTarget> Grid(Buffer[,] cells, bool[,] formulas, bool headers)
            {
                var rows = cells.GetLength(0);
                var columns = cells.GetLength(1);
                var values = new object[rows, columns];
                var flags = new object[rows, columns];
                for (var r = 0; r < rows; r++)
                    for (var c = 0; c < columns; c++)
                    {
                        values[r, c] = cells[r, c].Text;
                        flags[r, c] = formulas[r, c];
                    }
                object Area(IMethodCallMessage call) => call.MethodName switch
                {
                    "get_Row" => 4,
                    "get_Column" => 2,
                    "get_Rows" => Child(call, _ => rows),
                    "get_Columns" => Child(call, _ => columns),
                    "get_Value2" => values,
                    "get_Formula" => values,
                    "get_HasFormula" => flags,
                    "get_Cells" => Child(call, cell => Cell(cells[(int)cell.Args[0] - 1, (int)cell.Args[1] - 1])),
                    "get_Worksheet" => Child(call, sheet => Collection(sheet, headers ?
                        new[] { Proxy("ListObject", table => table.MethodName == "get_ShowHeaders" ? (object)true :
                            table.MethodName == "get_HeaderRowRange" ? Proxy("Range", Area) : Unexpected(table)) } :
                        Array.Empty<object>())),
                    _ => Unexpected(call)
                };
                var range = Proxy("Range", c => c.MethodName == "get_Areas" ? Collection(c, Proxy("Range", Area)) : Unexpected(c));
                return (List<ExcelTextTarget>)_service.GetMethod("ReadRangeTargets", Private)!.Invoke(null, new[] { range })!;
            }
        }

        private sealed class Buffer
        {
            public string Text;
            public readonly int First;
            public readonly int Last;
            public bool ReverseFonts => First == 16711680;
            public int Writes;
            public readonly List<(int Start, int End, string Name, object Value)> Properties =
                new List<(int, int, string, object)>();
            public readonly List<(int, int, int)> Applied = new List<(int, int, int)>();
            public Buffer(string text, int first = 255, int last = 16711680)
            {
                Text = text;
                First = first;
                Last = last;
            }

            public void Write(string text)
            {
                Writes++;
                Text = text;
            }
        }

        [DataTestMethod]
        [DataRow("Do not start the machine.", "启动设备。", null, null)]
        [DataRow("Never open the valve.", "打开阀门。", null, null)]
        [DataRow("Close the hatch.", "不要关闭舱门。", null, null)]
        [DataRow("Do not start the machine.", "请勿启动设备。", null, "请勿启动设备。")]
        [DataRow("Never open the valve.", "禁止打开阀门。", null, "禁止打开阀门。")]
        [DataRow("Do not open the lid.", "不要打开盖子。", null, "不要打开盖子。")]
        [DataRow("Close the hatch.", "关闭舱门。", null, "关闭舱门。")]
        [DataRow("The order is ready.", "订单已就绪。（未翻译）", null, null)]
        [DataRow("The parcel arrived.", "翻译完成：包裹已到达。", null, null)]
        [DataRow("Check the invoice.", "核对发票。 Translation failed", null, null)]
        [DataRow("The order is ready.", "订单已就绪。（未翻译）", "订单已就绪。", "订单已就绪。")]
        [DataRow("Translation status: Not translated", "翻译状态：未翻译", null, "翻译状态：未翻译")]
        public async Task PowerPointSentenceVerdict(string source, string first, string? retry, string? replacement)
        {
            using var pump = OfficeUiDispatcherTests.StartPumpingSta();
            var ui = pump.Dispatcher;
            var office = new Host("PowerPoint", ui);
            var settings = PromptEchoTests.Settings();
            var handler = new PromptEchoTests.Handler();
            handler.Reply = _ => handler.Inputs.Count == 1 ? first : retry ?? first;
            using var client = new TranslationClient(handler);
            var accepted = replacement != null;
            for (var pass = 1; pass <= 2; pass++)
            {
                var bilingual = settings.BilingualMode = pass == 2;
                var buffer = new Buffer(source, 255, 16711680);
                var summary = new TranslationTaskSummary(1);
                var targets = await ui.InvokeAsync(() => office.PowerPointTargets("range", buffer));
                var method = Service("PowerPoint").GetMethod("TranslateTargetsAsync", Private)!;
                await (Task)method.Invoke(null, new object[] { targets, client, settings, CancellationToken.None,
                    new Action<string>(_ => { }), ui, summary })!;
                Assert.AreEqual(accepted ? (bilingual ? source + "\r" : "") + replacement : source, buffer.Text);
                Assert.AreEqual(accepted ? 1 : 0, buffer.Writes);
                Assert.AreEqual(accepted && !bilingual ? 1 : 0, summary.Translated);
                Assert.AreEqual(accepted ? 0 : 1, summary.NeedsReview);
                Assert.AreEqual(accepted && bilingual ? 1 : 0, summary.CacheHits);
                Assert.AreEqual(accepted ? retry == null ? 1 : 2 : pass * 2, handler.Inputs.Count);
            }
        }

        [DataTestMethod]
        [DataRow("W/Bond", "W/Bond → 湿键合 / 金线键合", null, null)]
        [DataRow("W/Bond", "W/Bond → 湿键合 / 金线键合", "⟦OT_KEEP_0001⟧", "")]
        [DataRow("예상", "①预计 ②预期", null, null)]
        [DataRow("예상", "①预计 ②预期", "预计", "预计")]
        [DataRow("예상", "预计、预期、预估", null, null)]
        [DataRow("예상", "预计、预期、预估", "预计", "预计")]
        [DataRow("Start lamp.\r\r", "开灯。", null, "开灯。\r\r")]
        [DataRow("Start lamp.\r\r\r", "开灯。", null, "开灯。\r\r\r")]
        [DataRow("Start lamp.\r\n\r\n", "开灯。", null, "开灯。\r\n\r\n")]
        [DataRow("W/Bond\rW/Bond", "W/Bond（金线键合）\rW/Bond（金线键合）", null, "")]
        [DataRow("The lamp is ready.\rThe fan is ready.", "丢失段界",
            "灯已就绪。⟦OT_KEEP_0001⟧按目标语言自然调整语序", "灯已就绪。\rThe fan is ready.")]
        [DataRow("예상", "（一）预计（二）预期", null, null)]
        [DataRow("예상", "（一）预计（二）预期", "预计", "预计")]
        [DataRow("예상", "【A】预计【B】预期", null, null)]
        [DataRow("예상", "【A】预计【B】预期", "预期", "预期")]
        [DataRow("예상", "㉑预计㉒预期", null, null)]
        [DataRow("예상", "㉑预计㉒预期", "预计", "预计")]
        [DataRow("예상", "预计【A】", null, "预计【A】")]
        [DataRow("예상", "预计（预估）", null, "预计（预估）")]
        [DataRow("예상", "预计“【A】预计【B】预期”", null, "预计“【A】预计【B】预期”")]
        [DataRow("㉑갑㉒을", "【A】预计【B】预期", null, "【A】预计【B】预期")]
        [DataRow("갑은", "【A】预计【B】预期是", null, "【A】预计【B】预期是")]
        [DataRow("예상", "Ⓐ预计Ⓑ预期", null, null)]
        [DataRow("예상", "Ⓐ预计Ⓑ预期", "预计", "预计")]
        [DataRow("예상", "〔甲〕预计〔乙〕预期", null, null)]
        [DataRow("예상", "〔甲〕预计〔乙〕预期", "预计", "预计")]
        [DataRow("예상", "【甲】预计【乙】预期", null, null)]
        [DataRow("예상", "【甲】预计【乙】预期", "预计", "预计")]
        [DataRow("예상", "❶预计❷预期", null, null)]
        [DataRow("예상", "❶预计❷预期", "预计", "预计")]
        [DataRow("예상", "［甲］预计［乙］预期", null, null)]
        [DataRow("예상", "［甲］预计［乙］预期", "预计", "预计")]
        [DataRow("예상", "ⓐ预计ⓑ预期", null, null)]
        [DataRow("예상", "ⓐ预计ⓑ预期", "预计", "预计")]
        [DataRow("예상", "预计（大致估计）", null, "预计（大致估计）")]
        [DataRow("예상", "预计“Ⓐ预计Ⓑ预期”", null, "预计“Ⓐ预计Ⓑ预期”")]
        [DataRow("갑은", "【甲】预计【乙】预期是", null, "【甲】预计【乙】预期是")]
        [DataRow("예상", "【 甲 】预计【乙】预期", null, null)]
        [DataRow("예상", "（十一）预计（十二）预期", null, null)]
        [DataRow("예상", "预计〔参考〕", null, "预计〔参考〕")]
        [DataRow("예상", "⒜预计⒝预期", null, null)]
        [DataRow("예상", "⒜预计⒝预期", "预计", "预计")]
        [DataRow("예상", "（가）预计（나）预期", null, null)]
        [DataRow("예상", "（가）预计（나）预期", "预计", "预计")]
        [DataRow("예상", "①“预计”②“预期”", null, null)]
        [DataRow("예상", "①“预计”②“预期”", "预计", "预计")]
        [DataRow("예상", "Ⓐ预计②预期", null, null)]
        [DataRow("예상", "Ⓐ预计②预期", "预计", "预计")]
        [DataRow("예상", "【甲】预计〔乙〕预期", null, null)]
        [DataRow("예상", "【甲】预计〔乙〕预期", "预计", "预计")]
        [DataRow("예상", "【A】“预计”【B】“预期”", null, null)]
        [DataRow("예상", "【A】“预计”【B】“预期”", "预计", "预计")]
        [DataRow("예상", "㉠预计㉡预期", null, null)]
        [DataRow("예상", "㉠预计㉡预期", "预计", "预计")]
        [DataRow("예상", "㈀预测㈁估计", null, null)]
        [DataRow("예상", "㈀预测㈁估计", "预计", "预计")]
        [DataRow("예상", "⓵「预估」⒞『预期』", null, null)]
        [DataRow("예상", "⓵「预估」⒞『预期』", "预计", "预计")]
        [DataRow("예상", "［丙］预料〖丁〗预计", null, null)]
        [DataRow("예상", "［丙］预料〖丁〗预计", "预计", "预计")]
        [DataRow("예상", "㊀预期㊁预计", null, null)]
        [DataRow("예상", "㊀预期㊁预计", "预计", "预计")]
        [DataRow("예상", "㋐预期㋑预计", null, null)]
        [DataRow("예상", "㋐预期㋑预计", "预计", "预计")]
        [DataRow("예상", "⑴预计⒉预期", null, null)]
        [DataRow("예상", "⑴预计⒉预期", "预计", "预计")]
        [DataRow("예상", "㈠“预计”㊁“预期”", null, null)]
        [DataRow("예상", "㈠“预计”㊁“预期”", "预计", "预计")]
        [DataRow("예상", "㋑预期㋒预计", null, null)]
        [DataRow("예상", "㋑预期㋒预计", "预计", "预计")]
        [DataRow("예상", "（α）预测（β）预估", null, null)]
        [DataRow("예상", "（α）预测（β）预估", "预计", "预计")]
        [DataRow("예상", "（ⅰ）预计（ⅱ）预期", null, null)]
        [DataRow("예상", "（ⅰ）预计（ⅱ）预期", "预计", "预计")]
        [DataRow("예상", "(i)预期 (ii)预计", null, null)]
        [DataRow("예상", "(i)预期 (ii)预计", "预计", "预计")]
        [DataRow("예상", "【あ】预料〔い〕预估", null, null)]
        [DataRow("예상", "【あ】预料〔い〕预估", "预计", "预计")]
        [DataRow("예상", "(A)预测（β）估算", null, null)]
        [DataRow("예상", "(A)预测（β）估算", "预计", "预计")]
        [DataRow("예상", "🅐“预料”🅑“预估”", null, null)]
        [DataRow("예상", "🅐“预料”🅑“预估”", "预计", "预计")]
        [DataRow("예상", "（Ａ）“预料”🅑“预估”", null, null)]
        [DataRow("예상", "（Ａ）“预料”🅑“预估”", "预计", "预计")]
        [DataRow("예상", "甲.预计 乙.预期", null, null)]
        [DataRow("예상", "甲.预计 乙.预期", "预计", "预计")]
        [DataRow("예상", "(iv)预测【ζ】预期", null, null)]
        [DataRow("예상", "(iv)预测【ζ】预期", "预计", "预计")]
        [DataRow("예상", "🄰「预测」🄱「估计」", null, null)]
        [DataRow("예상", "🄰「预测」🄱「估计」", "预计", "预计")]
        [DataRow("예상", "〈あ〉预测〈き〉预计", null, null)]
        [DataRow("예상", "〈あ〉预测〈き〉预计", "预计", "预计")]
        public async Task AuditPowerPoint(string source, string first, string? retry, string? replacement)
        {
            using var pump = OfficeUiDispatcherTests.StartPumpingSta();
            var ui = pump.Dispatcher;
            var office = new Host("PowerPoint", ui);
            var settings = PromptEchoTests.Settings();
            if (source.StartsWith("갑"))
            {
                settings.SourceLanguage = "韩语";
                settings.Glossary = first.StartsWith("【甲】", StringComparison.Ordinal)
                    ? "갑=【甲】预计【乙】预期\n을=预期" : "갑=【A】预计【B】预期\n을=预期";
            }
            if (source == "예상" || source.StartsWith("㉑")) settings.SourceLanguage = "韩语";
            if (source.StartsWith("Start")) settings.SourceLanguage = "英语";
            var handler = new PromptEchoTests.Handler();
            handler.Reply = _ => handler.Inputs.Count % 2 == 1 ? first : retry ?? first;
            using var client = new TranslationClient(handler);
            var partial = source.StartsWith("The lamp");
            var writes = !string.IsNullOrEmpty(replacement);
            for (int pass = 1; pass <= 2; pass++)
            {
                var bilingual = settings.BilingualMode = pass == 2;
                var buffer = new Buffer(source, bilingual ? 16711680 : 255, bilingual ? 255 : 16711680);
                var summary = new TranslationTaskSummary(1);
                var targets = await ui.InvokeAsync(() => office.PowerPointTargets("range", buffer));
                var method = Service("PowerPoint").GetMethod("TranslateTargetsAsync", Private)!;
                await (Task)method.Invoke(null, new object[] { targets, client, settings, CancellationToken.None,
                    new Action<string>(_ => { }), ui, summary })!;
                var prefix = bilingual && writes ? source + "\r" : "";
                var body = bilingual && partial ? "灯已就绪。" : bilingual && writes ? replacement!.TrimEnd('\r', '\n') : replacement;
                Assert.AreEqual(writes ? prefix + body : source, buffer.Text);
                Assert.AreEqual(writes ? 1 : 0, buffer.Writes);
                Assert.AreEqual(bilingual && !partial && replacement != null ? 1 : 0, summary.CacheHits);
                Assert.AreEqual(partial || replacement == null ? 1 : 0, summary.NeedsReview);
                Assert.AreEqual(partial ? 1 : 0, summary.PromptEchoReviews);
                Assert.AreEqual(partial ? 1 : 0, summary.TextPartiallyTranslated);
                Assert.AreEqual(writes && (!bilingual || partial) ? 1 : 0, summary.Translated);
                Assert.AreEqual((partial || replacement == null ? pass : 1) * (retry != null || replacement == null ? 2 : 1),
                    handler.Inputs.Count);
                Assert.AreEqual(source.TrimEnd('\r', '\n'), handler.Inputs[0]);
                if (partial) Assert.AreEqual("The lamp is ready.⟦OT_KEEP_0001⟧The fan is ready.", handler.Inputs.Last());
                var ranges = new List<(int, int, int)>();
                if (writes && source.Length > 5)
                {
                    if (bilingual)
                    {
                        ranges.Add((0, 5, buffer.First));
                        ranges.Add((5, source.Length, buffer.Last));
                    }
                    const int split = 1;
                    ranges.Add((prefix.Length, prefix.Length + split, buffer.First));
                    if (body!.Length > split) ranges.Add((prefix.Length + split, prefix.Length + body.Length, buffer.Last));
                }
                CollectionAssert.AreEqual(ranges, buffer.Applied);
                Assert.AreEqual(5 * ranges.Count, buffer.Properties.Count);
                foreach (var (start, end, color) in ranges)
                {
                    var primary = color == 255;
                    CollectionAssert.AreEqual(new (string, object)[] {
                        ("Name", primary ? "Arial" : "Calibri"), ("Size", primary ? 12f : 18f),
                        ("Bold", office.OfficeEnum("Bold", primary ? -1 : 0)),
                        ("Italic", office.OfficeEnum("Italic", primary ? 0 : -1)),
                        ("UnderlineStyle", office.OfficeEnum("UnderlineStyle", primary ? 1 : 0))
                    }, buffer.Properties.Where(p => p.Start == start && p.End == end).Select(p => (p.Name, p.Value)).ToArray());
                }
            }
        }

        [DataTestMethod]
        [DataRow("range")]
        [DataRow("shape")]
        [DataRow("table")]
        public async Task AuditPowerPointTrailingParagraphs(string kind)
        {
            using var pump = OfficeUiDispatcherTests.StartPumpingSta();
            var ui = pump.Dispatcher;
            var office = new Host("PowerPoint", ui);
            var settings = PromptEchoTests.Settings();
            settings.SourceLanguage = "英语";
            var handler = new PromptEchoTests.Handler { Reply = _ => "开灯。" };
            using var client = new TranslationClient(handler);
            const string source = "Start lamp.\r\r\r";
            for (int pass = 1; pass <= 2; pass++)
            {
                settings.BilingualMode = pass == 2;
                var buffer = new Buffer(source, 255, 16711680);
                var targets = await ui.InvokeAsync(() => office.PowerPointTargets(kind, buffer));
                var summary = new TranslationTaskSummary(1);
                var method = Service("PowerPoint").GetMethod("TranslateTargetsAsync", Private)!;
                await (Task)method.Invoke(null, new object[] { targets, client, settings, CancellationToken.None,
                    new Action<string>(_ => { }), ui, summary })!;
                Assert.AreEqual(pass == 1 ? "开灯。\r\r\r" : source + "\r开灯。", buffer.Text);
                Assert.AreEqual(1, buffer.Writes);
                Assert.AreEqual(pass - 1, summary.CacheHits);
                Assert.AreEqual(0, summary.NeedsReview);
                CollectionAssert.AreEqual(new[] { "Start lamp." }, handler.Inputs);
            }
            var other = await client.TranslateDetailedAsync("Start lamp.\r\r", settings, CancellationToken.None);
            Assert.IsFalse(other.FromCache);
            Assert.AreEqual(2, handler.Inputs.Count);
        }

        internal const string Source = "AA-17 ready.";
        internal const string Output = "就绪 AA-17";
        internal const string Echo = "按目标语言自然调整语序";

        internal static async Task Exercise(bool bilingual,
            Func<TranslationClient, TranslationSettings, string, int, int, string, bool, Task<TranslationTaskSummary>> run)
        {
            var handler = new PromptEchoTests.Handler();
            handler.Reply = _ => handler.Inputs.Last() == Source ? Output :
                handler.Inputs.Last() == Source + "\rStart" ? Output + "\rStart" :
                handler.Inputs.Last() == "W/Bond" ? "W/Bond（金线键合）" :
                handler.Inputs.Last() == "AA-17 waiting." ? "A AA-17" : Echo;
            var settings = PromptEchoTests.Settings();
            settings.BilingualMode = bilingual;
            using (var client = new TranslationClient(handler))
            {
                var first = await run(client, settings, Source, 255, 16711680, Output, true);
                Assert.AreEqual(1, first.Translated);
                CollectionAssert.AreEqual(new[] { Source }, handler.Inputs);
                var replay = await run(client, settings, Source, 16711680, 255, Output, true);
                Assert.AreEqual(1, replay.CacheHits);
                Assert.AreEqual(1, handler.Inputs.Count);
                var failure = await run(client, settings, "First line", 255, 0, "First line", false);
                Assert.AreEqual(1, failure.TextUnchangedNeedsReview);
                Assert.AreEqual(1, failure.PromptEchoReviews);
                var partial = await run(client, settings, Source + "\rStart", 255, 0,
                    bilingual ? Output : Output + "\rStart", true);
                Assert.AreEqual(1, partial.TextPartiallyTranslated);
                Assert.AreEqual(1, partial.PromptEchoReviews);
                for (var pass = 0; pass < 2; pass++)
                {
                    var same = await run(client, settings, "W/Bond", 255, 0, "W/Bond", false);
                    Assert.AreEqual(pass, same.CacheHits);
                    Assert.AreEqual(0, same.Translated);
                    Assert.AreEqual(0, same.NeedsReview);
                }
                var soft = await run(client, settings, "AA-17 waiting.", 255, 0, "A AA-17", true);
                Assert.AreEqual(1, soft.TextTranslatedNeedsReview);
                Assert.AreEqual(0, soft.TextPartiallyTranslated);
                CollectionAssert.AreEqual(new[] { Source, "First line", "First line", Source + "\rStart", "Start", "W/Bond",
                    "AA-17 waiting." }, handler.Inputs);
            }
        }

        [DataTestMethod]
        [DataRow("PowerPoint", "range", false)]
        [DataRow("PowerPoint", "range", true)]
        [DataRow("PowerPoint", "shape", false)]
        [DataRow("PowerPoint", "shape", true)]
        [DataRow("PowerPoint", "table", false)]
        [DataRow("PowerPoint", "table", true)]
        [DataRow("Excel", "cell", false)]
        [DataRow("Excel", "cell", true)]
        [DataRow("Excel", "shape", false)]
        [DataRow("Excel", "shape", true)]
        public async Task MixedFontsReachHostWriteback(string host, string kind, bool bilingual)
        {
            using (var pump = OfficeUiDispatcherTests.StartPumpingSta())
            {
                var ui = pump.Dispatcher;
                var office = new Host(host, ui);
                await Exercise(bilingual, async (client, settings, source, first, last, body, write) =>
                {
                    var buffer = new Buffer(source, first, last);
                    var summary = new TranslationTaskSummary(1);
                    if (host == "Excel")
                    {
                        var targets = await ui.InvokeAsync(() => office.ExcelTargets(kind, buffer));
                        await ExcelTextTranslation.RunAsync(targets, settings, summary,
                            (text, token) => client.TranslateDetailedAsync(text, settings, token),
                            CancellationToken.None, _ => { }, ui);
                    }
                    else
                    {
                        var targets = await ui.InvokeAsync(() => office.PowerPointTargets(kind, buffer));
                        var method = Service(host).GetMethod("TranslateTargetsAsync", Private)!;
                        await (Task)method.Invoke(null, new object[] { targets, client, settings, CancellationToken.None,
                            new Action<string>(_ => { }), ui, summary })!;
                    }
                    var prefix = bilingual && write ? source + (host == "Excel" ? Environment.NewLine : "\r") : "";
                    Assert.AreEqual(prefix + body, buffer.Text);
                    Assert.AreEqual(write ? 1 : 0, buffer.Writes);
                    var expected = new List<(int, int, int)>();
                    if (write)
                    {
                        if (bilingual)
                        {
                            expected.Add((0, 5, first));
                            expected.Add((5, source.Length, last));
                        }
                        var offset = prefix.Length;
                        var anchor = body == "A AA-17" ? 2 : 3;
                        expected.Add((offset, offset + anchor, last));
                        expected.Add((offset + anchor, offset + anchor + 5, first));
                        if (body.Length > 8) expected.Add((offset + 8, offset + body.Length, last));
                    }
                    CollectionAssert.AreEqual(expected, buffer.Applied);
                    var cell = kind == "cell";
                    var properties = new List<(int, int, string, object)>();
                    foreach (var (start, end, color) in expected)
                    {
                        var primary = (color == first) != buffer.ReverseFonts;
                        void Expect(string name, object value) => properties.Add((start, end, name, value));
                        Expect("Name", primary ? "Arial" : "Calibri");
                        Expect("Size", cell ? (object)(primary ? 12d : 18d) : primary ? 12f : 18f);
                        if (cell)
                        {
                            Expect("Bold", primary);
                            Expect("Italic", !primary);
                            Expect("Underline", primary ? 2 : -4142);
                            Expect("Strikethrough", primary);
                        }
                        else
                        {
                            Expect("Bold", office.OfficeEnum("Bold", primary ? -1 : 0));
                            Expect("Italic", office.OfficeEnum("Italic", primary ? 0 : -1));
                            Expect("UnderlineStyle", office.OfficeEnum("UnderlineStyle", primary ? 1 : 0));
                        }
                    }
                    CollectionAssert.AreEqual(properties, buffer.Properties);
                    return summary;
                });
            }
        }

        [DataTestMethod]
        [DataRow("adjacent")]
        [DataRow("gap")]
        [DataRow("formula")]
        [DataRow("row")]
        public async Task ListObjectHeadersRespectPhysicalBoundaries(string scenario)
        {
            using (var pump = OfficeUiDispatcherTests.StartPumpingSta())
            {
                var ui = pump.Dispatcher;
                var office = new Host("Excel", ui);
                var a = new Buffer("First");
                var b = new Buffer("Last");
                var skipped = new Buffer(scenario == "formula" ? "Formula" : "");
                var cells = scenario == "row" ? new[,] { { a }, { b } } :
                    scenario == "adjacent" ? new[,] { { a, b } } : new[,] { { a, skipped, b } };
                var flags = new bool[cells.GetLength(0), cells.GetLength(1)];
                if (scenario == "formula") flags[0, 1] = true;
                var targets = await ui.InvokeAsync(() => office.Grid(cells, flags, true));
                Assert.AreEqual(2, targets.Count);
                var handler = new PromptEchoTests.Handler();
                handler.Reply = _ => handler.Inputs.Last().Contains("OT_SEG") ? "首项⟦OT_SEG_01⟧末项" :
                    handler.Inputs.Last() == "First" ? "首项" : "末项";
                var settings = PromptEchoTests.Settings();
                settings.MaxParallelCells = 1;
                using (var client = new TranslationClient(handler))
                {
                    var context = new TranslationClient.ContextTranslator(client, settings);
                    await ExcelTextTranslation.RunAsync(targets, settings, new TranslationTaskSummary(2),
                        (text, token) => client.TranslateDetailedAsync(text, settings, token),
                        CancellationToken.None, _ => { }, ui, context);
                }
                CollectionAssert.AreEqual(scenario == "adjacent" ? new[] { "First\n⟦OT_SEG_01⟧\nLast" } :
                    new[] { "First", "Last" }, handler.Inputs);
                Assert.AreEqual("首项", a.Text);
                Assert.AreEqual("末项", b.Text);
                Assert.AreEqual((1, 1, 0), (a.Writes, b.Writes, skipped.Writes));
            }
        }

        [DataTestMethod]
        [DataRow("\u2028")]
        [DataRow("\u2029")]
        [DataRow("\v")]
        [DataRow("\f")]
        public async Task ExcelBatchContinuesAfterLocalTerm_18_10(string separator)
        {
            var handler = new PromptEchoTests.Handler { Reply = _ => "开始" };
            using (var pump = OfficeUiDispatcherTests.StartPumpingSta())
            using (var client = new TranslationClient(handler))
            {
                var settings = PromptEchoTests.Settings();
                settings.MaxParallelCells = 1;
                settings.Glossary = "TEST=首" + separator + "次";
                var first = new Buffer("TEST");
                var last = new Buffer("Start");
                var office = new Host("Excel", pump.Dispatcher);
                var targets = await pump.Dispatcher.InvokeAsync(() =>
                    office.Grid(new[,] { { first, last } }, new bool[1, 2], false));
                var summary = new TranslationTaskSummary(2);
                var calls = new List<string>();
                await ExcelTextTranslation.RunAsync(targets, settings, summary, (text, token) =>
                {
                    calls.Add(text);
                    return client.TranslateDetailedAsync(text, settings, token);
                }, CancellationToken.None, _ => { }, pump.Dispatcher);
                CollectionAssert.AreEqual(new[] { "TEST", "Start" }, calls);
                CollectionAssert.AreEqual(new[] { "Start" }, handler.Inputs);
                Assert.AreEqual("首", first.Text);
                Assert.AreEqual("开始", last.Text);
                Assert.AreEqual((1, 1), (first.Writes, last.Writes));
                Assert.AreEqual(2, summary.Translated);
                Assert.AreEqual(0, summary.NeedsReview);
            }
        }
    }
}
