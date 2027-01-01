using System.Linq;
using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeTranslate.Core;

namespace OfficeTranslate.Tests
{
    [TestClass]
    public sealed class SourceLanguageProtectorTests
    {
        [TestMethod]
        public void Protect_MixedChineseEnglish_ProtectsEnglishSegment()
        {
            var text = "今天天气不错，API运行正常。";
            var protectedText = SourceLanguageProtector.Protect(text, "简体中文");

            Assert.IsTrue(protectedText.HasProtectedSegments);
            Assert.IsFalse(protectedText.IsFullyProtected);
            Assert.AreEqual(text, protectedText.OriginalText);
            // The foreign segment is replaced by a placeholder token.
            StringAssert.Contains(protectedText.Text, "⟦OT_KEEP_");
            Assert.IsFalse(protectedText.Text.Contains("API"));
        }

        [TestMethod]
        public void Restore_RoundTrip_PutsProtectedSegmentBack()
        {
            var protectedText = SourceLanguageProtector.Protect("今天天气不错，API运行正常。", "简体中文");

            var restored = protectedText.Restore("今天天气很好，⟦OT_KEEP_0001⟧运行正常。");

            Assert.AreEqual("今天天气很好，API运行正常。", restored);
        }

        [TestMethod]
        public void Protect_PureEnglish_WithChineseSource_IsFullyProtected()
        {
            var protectedText = SourceLanguageProtector.Protect("hello world", "简体中文");

            Assert.IsTrue(protectedText.IsFullyProtected);
            Assert.IsFalse(protectedText.HasProtectedSegments && !protectedText.IsFullyProtected);
        }

        [TestMethod]
        public void Restore_TamperedToken_ThrowsProtectedContentException()
        {
            var protectedText = SourceLanguageProtector.Protect("调用API接口", "简体中文");

            Assert.ThrowsException<ProtectedContentException>(() =>
                protectedText.Restore("调用⟦OT_KEEP_9999⟧接口"));
        }

        [TestMethod]
        public void Restore_DroppedToken_ThrowsProtectedContentException()
        {
            var protectedText = SourceLanguageProtector.Protect("调用API接口", "简体中文");

            // The model translated the sentence but silently dropped the placeholder.
            Assert.ThrowsException<ProtectedContentException>(() =>
                protectedText.Restore("调用接口"));
        }

        [TestMethod]
        public void ProtectedLiteralsRequireWholeSpellingAndPerParagraphCounts()
        {
            var part = SourceLanguageProtector.Protect("用API启动\r用APIX和API启动", "简体中文");
            Assert.IsTrue(part.PreservesProtectedSegmentsInOrder("Start API.\rStart APIX, then API."));
            Assert.IsFalse(part.PreservesProtectedSegmentsInOrder("Start APIX.\rStart APIX, then API."));
            Assert.IsFalse(part.PreservesProtectedSegmentsInOrder("Start API, API.\rStart APIX."));
            Assert.IsFalse(part.PreservesProtectedSegmentsInOrder("Start API.\rStart APIX, then API and API."));
            Assert.IsFalse(part.PreservesProtectedSegmentsInOrder("Start API.\rStart APIX, then API_2."));
        }

        [TestMethod]
        public void PreservesProtectedSegmentsInOrder_DetectsReorderAndLoss()
        {
            var protectedText = SourceLanguageProtector.Protect("使用API和SDK开发", "简体中文");

            Assert.IsTrue(protectedText.PreservesProtectedSegmentsInOrder("使用API和SDK开发"));
            Assert.IsTrue(protectedText.PreservesProtectedSegmentsInOrder("使用SDK和API开发"));
            Assert.IsFalse(protectedText.PreservesProtectedSegmentsInOrder("使用SDK和API及API开发"));
            Assert.IsFalse(protectedText.PreservesProtectedSegmentsInOrder("使用API开发"));
        }

        [TestMethod]
        public void Protect_LayoutSeparators_RoundTripsNewlines()
        {
            var protectedText = SourceLanguageProtector.Protect("第一行\r\n第二行", "简体中文");

            Assert.IsTrue(protectedText.HasProtectedSegments);
            var restored = protectedText.Restore("Line1⟦OT_KEEP_0001⟧Line2");

            Assert.AreEqual("Line1\r\nLine2", restored);
        }

        [DataTestMethod]
        [DataRow("测试⟦OT_KEEP_0002⟧")]
        [DataRow("⟦OT_KEEP_0001⟧测试")]
        [DataRow("⟦OT_KEEP_0001⟧测试⟦OT_KEEP_0002⟧⟦OT_KEEP_0002⟧")]
        [DataRow("⟦OT_KEEP_0001⟧测试⟦OT_KEEP_0002⟧⟦OT_KEEP_0003⟧")]
        public void RestoreRequiresAllIssuedTokensExactlyOnce(string output)
        {
            var part = SourceLanguageProtector.Protect("API测试SDK", "简体中文");
            Assert.ThrowsException<ProtectedContentException>(() => part.Restore(output));
        }

        [TestMethod]
        public void RestoreAllowsVariantAndLiteralButForbidsCrossParagraphMovement()
        {
            var part = SourceLanguageProtector.Protect("API测试\rSDK版本", "简体中文");
            Assert.ThrowsException<ProtectedContentException>(() =>
                part.Restore("⟦OT_KEEP_0003⟧测试⟦OT_KEEP_0002⟧⟦OT_KEEP_0001⟧版本"));
            Assert.AreEqual("API测试\rSDK版本", part.Restore("［ＯＴ＿ＫＥＥＰ＿０００１］测试⟦OT_KEEP_0002⟧⟦OT_KEEP_0003⟧版本"));
            var literal = SourceLanguageProtector.Protect("⟦OT_KEEP_0001⟧\r测试", "自动检测");
            Assert.AreEqual("⟦OT_KEEP_0001⟧\r试验", literal.Restore("⟦OT_KEEP_0001⟧⟦OT_KEEP_0002⟧试验"));
        }

        [TestMethod]
        public void IsAutomatic_RecognizesAutoDetect()
        {
            Assert.IsTrue(SourceLanguageProtector.IsAutomatic("自动检测"));
            Assert.IsTrue(SourceLanguageProtector.IsAutomatic(""));
            Assert.IsTrue(SourceLanguageProtector.IsAutomatic(null!));
            Assert.IsFalse(SourceLanguageProtector.IsAutomatic("简体中文"));
        }

        [DataTestMethod]
        [DataRow("API")]
        [DataRow("APIX")]
        [DataRow("F/Chip")]
        [DataRow("X/Board")]
        [DataRow("QX-17-A")]
        public void WholeTokenMatrix_18_05(string spelling)
        {
            var part = SourceLanguageProtector.Protect("用" + spelling + "启动", "简体中文");
            Assert.IsTrue(part.PreservesProtectedSegmentsInOrder("使用" + spelling + "开发"));
            Assert.IsTrue(part.PreservesProtectedSegmentsInOrder("Start " + spelling + "."));
            foreach (var connector in new[] { "-", "/", "_", ".", "" })
            {
                foreach (var extended in new[] { "X" + connector + spelling, spelling + connector + "X" })
                    Assert.IsFalse(part.PreservesProtectedSegmentsInOrder("Start " + extended + "."), extended);
            }
            Assert.IsFalse(part.PreservesProtectedSegmentsInOrder(spelling + " " + spelling));
            Assert.IsFalse(part.PreservesProtectedSegmentsInOrder(spelling.ToLowerInvariant()));
        }

        [TestMethod]
        public void SourceOwnershipAndBoundariesAreDisjoint()
        {
            var glossary = new TextGlossary("A=部件\nA QX=错误\nQX-17-A=完整\n모듈=Module");
            var plan = new ParagraphPlan("Translation: A QX-17-A 모듈을 12.5 V F/Chip.", "", glossary);
            var expected = new[] { "Translation: ", "A", " ", "QX-17-A", " ", "모듈", "을 ", "12.5 V", " ", "F/Chip", "." };
            var kinds = new[] { SpanKind.Label, SpanKind.Term, SpanKind.Body, SpanKind.Term, SpanKind.Body,
                SpanKind.Term, SpanKind.Body, SpanKind.Quantity, SpanKind.Body, SpanKind.Technical, SpanKind.Body };
            Assert.AreEqual(expected.Length, plan.Spans.Length);
            var position = 0;
            for (var i = 0; i < expected.Length; i++)
            {
                var span = plan.Spans[i];
                Assert.AreEqual(position, span.Start);
                Assert.AreEqual(expected[i], span.Value);
                Assert.AreEqual(kinds[i], span.Kind);
                position += expected[i].Length;
                Assert.AreEqual(position, span.End);
            }
            Assert.AreEqual(plan.Text.Length, position);
            var candidate = Allocation.Match(plan, "请检查F/Chip和Module，完整及部件，12.5 V。", 0)!;
            Assert.AreEqual(5, candidate.Anchors.Length);
            CollectionAssert.AreEqual(new[] { (13, 1, 20, 2), (15, 7, 17, 2), (23, 2, 10, 6),
                (27, 6, 23, 6), (34, 6, 3, 6) }, candidate.Anchors.OrderBy(a => a.Start)
                .Select(a => (a.Start, a.Length, a.TargetStart, a.TargetLength)).ToArray());
            var occupied = new bool[candidate.Text.Length];
            foreach (var anchor in candidate.Anchors)
            {
                for (var i = anchor.TargetStart; i < anchor.TargetStart + anchor.TargetLength; i++)
                {
                    Assert.IsFalse(occupied[i]);
                    occupied[i] = true;
                }
            }
            Assert.IsNull(Allocation.Match(plan, candidate.Text.Replace("12.5 V", "12.5\tV"), 0));
            Assert.IsNull(Allocation.Match(plan, candidate.Text.Replace("F/Chip", "F/Chip-X"), 0));
            Assert.IsNull(Allocation.Match(plan, candidate.Text.Replace("Module", "module"), 0));
        }

        [DataTestMethod]
        [DataRow("and/or", false)]
        [DataRow("X/Board", true)]
        [DataRow("F/Chip.", true)]
        [DataRow("W/Bond", true)]
        [DataRow("F / Chip", false)]
        [DataRow("모듈/모바일", false)]
        [DataRow("X/Board-X", false)]
        [DataRow("API\u0301", false)]
        public void AutomaticRecognitionIsConservative(string text, bool protect)
        {
            Assert.AreEqual(protect, SourceLanguageProtector.Protect(text, "自动检测").HasProtectedSegments);
            Assert.IsNull(new TextGlossary("API=接口").MatchTerms(text));
        }

        [TestMethod]
        public void BudgetPreservesWholeWordsAndTextElements()
        {
            var word = "abc" + new string('x', 498);
            var source = "Translation: " + word + " 😀e\u0301 QX-17-A";
            var plan = new ParagraphPlan(source, "", new TextGlossary(""));
            var position = 0;
            foreach (var slice in plan.Split(500))
            {
                Assert.AreEqual(position, slice.Offset);
                Assert.AreEqual(source.Substring(position, slice.Text.Length), slice.Text);
                Assert.IsFalse(slice.Text.StartsWith("\u0301"));
                Assert.IsFalse(char.IsHighSurrogate(slice.Text[slice.Text.Length - 1]));
                if (slice.Text.Contains("x")) Assert.AreEqual(word, slice.Text);
                position += slice.Text.Length;
            }
            Assert.AreEqual(source.Length, position);
        }

        [DataTestMethod]
        [DataRow("“（⟦OT_KEEP_0001⟧⟦OT_KEEP_0002⟧）”")]
        [DataRow("“（［ＯＴ＿ＫＥＥＰ＿０００１］[OT_KEEP_0002]）”")]
        public void AuditAdjacentMarkers(string raw)
        {
            var part = SourceLanguageProtector.Protect("Check F/Chip and W/Bond.", "英语");
            Assert.AreEqual("“（F/Chip W/Bond）”", part.RestorePart(raw, 0, true, out var spans));
            CollectionAssert.AreEqual(new[] { (6, 6, 2, 6), (17, 6, 9, 6) },
                spans.Select(a => (a.Start, a.Length, a.TargetStart, a.TargetLength)).ToArray());
        }

        [DataTestMethod]
        [DataRow("모듈/모바일", "Mobile/Module", 7, 0, -1)]
        [DataRow("모듈/모바일/회로", "Module/Mobile/Circuit", 0, 7, 14)]
        [DataRow("모듈/모바일/회로", "Circuit/Module/Mobile", 8, 15, 0)]
        public void AuditSlashIntervals(string source, string target, int module, int mobile, int circuit)
        {
            var plan = new ParagraphPlan(source, "韩语", new TextGlossary("모듈=Module\n모바일=Mobile\n회로=Circuit"));
            var expected = new List<(int, int, int, int)> { (0, 2, module, 6), (3, 3, mobile, 6) };
            if (circuit >= 0) expected.Add((7, 2, circuit, 7));
            var result = Allocation.Match(plan, target, 0)!;
            CollectionAssert.AreEqual(expected, result.Anchors.OrderBy(a => a.Start)
                .Select(a => (a.Start, a.Length, a.TargetStart, a.TargetLength)).ToArray());
            Assert.IsNull(Allocation.Match(plan, target + "/Module", 0));
            Assert.IsNull(Allocation.Match(plan, target.Replace("Module", "module"), 0));
            Assert.IsNull(Allocation.Match(plan, target.Replace("Module", "Module-X"), 0));
        }

        [DataTestMethod]
        [DataRow("Set -12 V.", 4, "-12 V", "设为-12 V。", 2)]
        [DataRow("Use 12  V.", 4, "12  V", "请使用12  V。", 3)]
        [DataRow("Use 12\tV.", 4, "12\tV", "请使用12\tV。", 3)]
        [DataRow("Use 3/4.", 4, "3/4", "请使用3/4。", 3)]
        [DataRow("Set - 12 V.", 4, "- 12 V", "设为- 12 V。", 2)]
        [DataRow("Set -12\u00A0V.", 4, "-12\u00A0V", "设为-12\u00A0V。", 2)]
        [DataRow("Set 12%.", 4, "12%", "设为12%。", 2)]
        [DataRow("Check 3 motors.", 6, "3", "检查3台电机。", 2)]
        [DataRow("Set －\u00A0．５ V.", 4, "－\u00A0．５ V", "请设为－\u00A0．５ V。", 3)]
        [DataRow("Set 12 V·s.", 4, "12 V·s", "设为12 V·s。", 2)]
        [DataRow("Set 12 V／s.", 4, "12 V／s", "设为12 V／s。", 2)]
        [DataRow("Set 12 V/\u00A0s.", 4, "12 V/\u00A0s", "设为12 V/\u00A0s。", 2)]
        [DataRow("Set 12 V·s.", 4, "12 V·s", "设为12 V·s后检查。", 2)]
        [DataRow("Set ＋\u00A0．５ V／s.", 4, "＋\u00A0．５ V／s", "请设为＋\u00A0．５ V／s后检查。", 3)]
        [DataRow("Set 12 V\u00A0·\u00A0s.", 4, "12 V\u00A0·\u00A0s", "设为12 V\u00A0·\u00A0s。", 2)]
        public void AuditQuantityIntervals(string source, int start, string value, string candidate, int target)
        {
            var plan = new ParagraphPlan(source, "英语", new TextGlossary(""));
            var span = plan.Required.Single();
            Assert.AreEqual((start, value, SpanKind.Quantity), (span.Start, span.Value, span.Kind));
            var anchor = Allocation.Match(plan, candidate, 0)!.Anchors.Single();
            Assert.AreEqual((start, value.Length, target, value.Length),
                (anchor.Start, anchor.Length, anchor.TargetStart, anchor.TargetLength));
        }

        [TestMethod]
        public void AuditScalarPropertiesAndTextElements()
        {
            const string source = "Ж\U0001E08Fб\u0889\u0897灯";
            CollectionAssert.AreEqual(new[] { 0, 3, 4, 6 }, UnicodeProperties.TextElements(source));
            Assert.AreEqual(Script.Cyrillic, SourceLanguageProtector.ScriptAt(source, 0));
            Assert.AreEqual(Script.Mark, SourceLanguageProtector.ScriptAt(source, 1));
            Assert.AreEqual(Script.Arabic, SourceLanguageProtector.ScriptAt(source, 4));
            Assert.AreEqual(Script.Mark, SourceLanguageProtector.ScriptAt(source, 5));
            Assert.AreEqual(4, SourceLanguageProtector.CountLetters(source));
            var plan = new ParagraphPlan("Inspect " + source + " today.", "英语", new TextGlossary(""));
            CollectionAssert.AreEqual(new[] { (8, 4), (12, 2), (14, 1) },
                plan.Required.Select(s => (s.Start, s.Value.Length)).ToArray());
        }

        [TestMethod]
        public void RepeatedBodyAndExplicitTermRespectDifferentBoundaries()
        {
            var repeated = new string('z', 1201);
            var prose = new ParagraphPlan(repeated, "", new TextGlossary(""));
            var term = new ParagraphPlan(repeated, "", new TextGlossary(repeated + "=标签"));
            CollectionAssert.AreEqual(new[] { 1201 }, prose.Split(500).Select(piece => piece.Text.Length).ToArray());
            Assert.AreEqual(repeated, term.Split(500).Single().Text);
        }
    }
}
