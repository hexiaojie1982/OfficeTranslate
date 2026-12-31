using System;
using System.Collections;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using OfficeTranslate.Core;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace OfficeTranslate.Tests
{
    [TestClass]
    public class PowerPointOcrSelectionTests
    {
        // Exercise the compiled OCR collector with strict Office-interface doubles.
        // Unexpected access (including unselected slides or ShapeRange in slide mode)
        // fails instead of silently returning a default value.
        private sealed class OfficeProxy : RealProxy
        {
            private readonly Func<IMethodCallMessage, object?> _call;
            public OfficeProxy(Type type, Func<IMethodCallMessage, object?> call) : base(type) { _call = call; }
            public override IMessage Invoke(IMessage message)
            {
                var call = (IMethodCallMessage)message;
                try { return new ReturnMessage(_call(call), null, 0, call.LogicalCallContext, call); }
                catch (Exception ex) { return new ReturnMessage(ex, call); }
            }
        }

        private static readonly Type Service = LoadService();
        private static readonly Assembly Interop = Service.GetField("_powerPoint", BindingFlags.Instance | BindingFlags.NonPublic)!.FieldType.Assembly;
        private static Type OfficeType(string name) => Interop.GetType("Microsoft.Office.Interop.PowerPoint." + name, true)!;
        private static object Proxy(string type, Func<IMethodCallMessage, object?> call) => new OfficeProxy(OfficeType(type), call).GetTransparentProxy();
        private static object Unexpected(IMethodCallMessage call) => throw new AssertFailedException("Unexpected Office access: " + call.MethodName);
        private static object Collection(string type, params object[] items) => Proxy(type, call =>
            call.MethodName == "GetEnumerator" ? items.GetEnumerator() : Unexpected(call));
        private static object Shape(string kind)
        {
            var shapeType = OfficeType("Shape").GetProperty("Type")!.PropertyType;
            return Proxy("Shape", call => call.MethodName == "get_Type" ? Enum.Parse(shapeType, kind) : Unexpected(call));
        }
        private static object Slide(params object[] shapes) => Proxy("Slide", call =>
            call.MethodName == "get_Shapes" ? Collection("Shapes", shapes) : Unexpected(call));
        private static object Selection(string kind, params object[] items) => Proxy("Selection", call =>
        {
            if (call.MethodName == "get_Type") return Enum.Parse(OfficeType("PpSelectionType"), kind);
            if (kind == "ppSelectionSlides" && call.MethodName == "get_SlideRange") return Collection("SlideRange", items);
            if (kind == "ppSelectionShapes" && call.MethodName == "get_ShapeRange") return Collection("ShapeRange", items);
            return Unexpected(call);
        });
        private static object CreateService(object? selection)
        {
            var window = selection == null ? null : Proxy("DocumentWindow", call =>
                call.MethodName == "get_Selection" ? selection : Unexpected(call));
            var application = Proxy("Application", call => call.MethodName == "get_ActiveWindow" ? window : Unexpected(call));
            return Service.GetConstructor(new[] { OfficeType("Application") })!.Invoke(new[] { application });
        }
        private static IList Read(object service) => (IList)Service.GetMethod("ReadSelectedOcrImages", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(service, null)!;
        private static bool HasImages(object service) => (bool)Service.GetMethod("HasSelectedOcrImage")!.Invoke(service, null)!;
        private static Type LoadService()
        {
            var configuration = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory).Parent!.Name;
            var path = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
                "../../../../../src/OfficeTranslate.PowerPointAddIn/bin/" + configuration + "/net48/OfficeTranslate.PowerPointAddIn.dll"));
            return Assembly.LoadFrom(path).GetType("OfficeTranslate.PowerPointAddIn.PowerPointTranslationService", true)!;
        }

        [DataTestMethod]
        [DataRow("slide", false)]
        [DataRow("slide", true)]
        [DataRow("text", true)]
        [DataRow("table", true)]
        [DataRow("body", false)]
        [DataRow("failure", true)]
        public async Task TextSelectionAndSlideUseOnlyConfirmedHeaderGroups(string mode, bool bilingual)
        {
            using (var pump = OfficeUiDispatcherTests.StartPumpingSta())
            {
                var writes = new List<string>();
                var handler = new PromptEchoTests.Handler();
                handler.Reply = prompt => mode == "failure" ? prompt :
                    handler.Inputs.Last().Contains("OT_SEG") ? "标题⟦OT_SEG_01⟧内容" :
                    handler.Inputs.Last() == "제목" ? "标题" : "内容";
                using (var client = new TranslationClient(handler))
                {
                    var settings = PromptEchoTests.Settings();
                    settings.BilingualMode = bilingual;
                    var targets = await pump.Dispatcher.InvokeAsync(() =>
                    {
                        var rangeType = OfficeType("Selection").GetProperty("TextRange2")!.PropertyType;
                        object Range(string text) => new OfficeProxy(rangeType, call =>
                        {
                            Assert.IsTrue(pump.Dispatcher.IsUiThread);
                            if (call.MethodName == "get_Text") return text;
                            if (call.MethodName == "get_Runs") return Range(text);
                            if (call.MethodName == "set_Text")
                            {
                                writes.Add((string)call.Args[0]);
                                return null;
                            }
                            return Unexpected(call);
                        }).GetTransparentProxy();
                        object Box(string text) => Proxy("Shape", call =>
                        {
                            if (call.MethodName == "get_Type") return Enum.Parse(OfficeType("Shape").GetProperty("Type")!.PropertyType, "msoTextBox");
                            if (call.MethodName == "get_HasTable") return Tri(call, false);
                            if (call.MethodName == "get_HasTextFrame") return Tri(call, true);
                            if (call.MethodName == "get_TextFrame2" || call.MethodName == "get_TextFrame")
                                return new OfficeProxy(((MethodInfo)call.MethodBase).ReturnType, frame =>
                                    frame.MethodName == "get_HasText" ? Tri(frame, true) :
                                    frame.MethodName == "get_TextRange" ? Range(text) : Unexpected(frame)).GetTransparentProxy();
                            if (call.MethodName == "get_Tags") return Proxy("Tags", tag => "");
                            return Unexpected(call);
                        });
                        var boxes = new[] { Box("제목"), Box("내용") };
                        object Table() => Proxy("Table", call =>
                        {
                            if (call.MethodName == "get_FirstRow") return mode == "table";
                            if (call.MethodName == "get_Rows" || call.MethodName == "get_Columns")
                                return new OfficeProxy(((MethodInfo)call.MethodBase).ReturnType, _ =>
                                    call.MethodName == "get_Rows" ? 1 : 2).GetTransparentProxy();
                            if (call.MethodName == "Cell")
                            {
                                var box = boxes[(int)call.Args[1] - 1];
                                return Proxy("Cell", cell => cell.MethodName == "get_Selected" ? true :
                                    cell.MethodName == "get_Shape" ? box : Unexpected(cell));
                            }
                            return Unexpected(call);
                        });
                        object selection;
                        if (mode == "text")
                            selection = Proxy("Selection", call => call.MethodName == "get_Type" ?
                                Enum.Parse(OfficeType("PpSelectionType"), "ppSelectionText") :
                                call.MethodName == "get_TextRange2" ? Range("제목") : throw new COMException());
                        else if (mode == "table" || mode == "body")
                            selection = Selection("ppSelectionShapes", Proxy("Shape", call =>
                                call.MethodName == "get_HasTable" ? Tri(call, true) :
                                call.MethodName == "get_Table" ? Table() : Unexpected(call)));
                        else selection = Selection("ppSelectionSlides", Slide(boxes));
                        return (IList)Service.GetMethod("ReadSelection", BindingFlags.Instance | BindingFlags.NonPublic)!
                            .Invoke(CreateService(selection), null)!;
                    });
                    var summary = new TranslationTaskSummary(targets.Count);
                    var method = Service.GetMethod("TranslateTargetsAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
                    await (Task)method.Invoke(null, new object[] { targets, client, settings, CancellationToken.None,
                        new Action<string>(_ => { }), pump.Dispatcher, summary })!;
                    if (mode == "failure")
                    {
                        Assert.AreEqual(0, writes.Count);
                        Assert.AreEqual(2, summary.TextUnchangedNeedsReview);
                        return;
                    }
                    var expected = new[] { (bilingual ? "제목\r" : "") + "标题", (bilingual ? "내용\r" : "") + "内容" };
                    CollectionAssert.AreEqual(expected.Take(mode == "text" ? 1 : 2).ToArray(), writes);
                    if (mode == "table") CollectionAssert.AreEqual(new[] { "제목\n⟦OT_SEG_01⟧\n내용" }, handler.Inputs);
                    else CollectionAssert.AreEqual(new[] { "제목", "내용" }.Take(writes.Count).ToArray(), handler.Inputs);
                }
            }
        }

        private static object Tri(IMethodCallMessage call, bool value) =>
            Enum.Parse(((MethodInfo)call.MethodBase).ReturnType, value ? "msoTrue" : "msoFalse");

        [TestMethod]
        public void SelectedSingleSlide_CollectsOnlyPictures()
        {
            var picture = Shape("msoPicture"); var linked = Shape("msoLinkedPicture");
            var service = CreateService(Selection("ppSelectionSlides", Slide(Shape("msoTextBox"), picture, Shape("msoAutoShape"), linked)));
            var images = Read(service);
            Assert.AreEqual(2, images.Count);
            Assert.AreSame(picture, images[0]); Assert.AreSame(linked, images[1]);
            Assert.IsTrue(HasImages(service));
        }

        [TestMethod]
        public void SelectedMultipleSlides_CollectsAllPicturesInSlideOrderAndSkipsEmptySlides()
        {
            var first = Shape("msoPicture"); var second = Shape("msoLinkedPicture"); var third = Shape("msoPicture");
            var service = CreateService(Selection("ppSelectionSlides",
                Slide(first, Shape("msoTextBox")), Slide(), Slide(Shape("msoAutoShape")), Slide(second, third)));
            var images = Read(service);
            Assert.AreEqual(3, images.Count);
            Assert.AreSame(first, images[0]); Assert.AreSame(second, images[1]); Assert.AreSame(third, images[2]);
            Assert.IsTrue(HasImages(service));
        }

        [TestMethod]
        public void SelectedShapes_KeepsExistingPictureFiltering()
        {
            var picture = Shape("msoPicture");
            var service = CreateService(Selection("ppSelectionShapes", Shape("msoTextBox"), picture));
            var images = Read(service);
            Assert.AreEqual(1, images.Count); Assert.AreSame(picture, images[0]);
            Assert.IsTrue(HasImages(service));
        }

        [TestMethod]
        public void SelectedMultipleSlidesWithoutPictures_ReturnsEmptyAndFailsPreflight()
        {
            var service = CreateService(Selection("ppSelectionSlides", Slide(Shape("msoTextBox")), Slide(), Slide(Shape("msoAutoShape"))));
            Assert.AreEqual(0, Read(service).Count); Assert.IsFalse(HasImages(service));
        }

        [DataTestMethod]
        [DataRow("ppSelectionNone")]
        [DataRow("ppSelectionText")]
        public void UnsupportedSelection_DoesNotReadSlideOrShapeRanges(string kind)
        {
            var service = CreateService(Selection(kind));
            Assert.AreEqual(0, Read(service).Count); Assert.IsFalse(HasImages(service));
        }

        [TestMethod]
        public void NoActiveWindow_ReturnsEmptyAndFailsPreflight()
        {
            var service = CreateService(null);
            Assert.AreEqual(0, Read(service).Count); Assert.IsFalse(HasImages(service));
        }

        [TestMethod]
        public void SelectionComFailure_FailsPreflight()
        {
            var selection = Proxy("Selection", call => throw new COMException("Selection unavailable"));
            Assert.IsFalse(HasImages(CreateService(selection)));
        }
    }
}
