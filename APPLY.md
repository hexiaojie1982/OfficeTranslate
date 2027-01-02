# OfficeTranslate 应用说明

当前开发版本 **2.3.21.0**，分支 `fix/security-audit-findings`。

## 分功能参数

「翻译服务设置 → 分功能参数」默认开启，适用于内网 vLLM / LiteLLM。使用官方 API 时请手动关闭。Ollama 使用原生请求格式。温度可在 0–2 范围内编辑，推理强度可选 off、low、high。

| 功能 | 温度 | 推理强度 | 保留思考 |
| --- | --- | --- | --- |
| 文本翻译、图片翻译、Chat 翻译 | 0.3 | off | 关闭 |
| Chat 对话、总结、改写 | 0.7 | low | 开启 |
| 纯 OCR | 0 | off | 关闭 |

三个宿主共用当前用户的 `%LOCALAPPDATA%\OfficeTranslate\settings.json`。旧配置缺少总开关时默认开启，缺少整个参数组时使用表中默认值。已保存的设置优先，手动关闭并保存后，重新加载仍保持关闭。点击「保存」才写入，取消放弃本次修改。设置窗口按已保存的语言显示，下次打开时使用新语言。原有默认服务为 Ollama，界面为简体中文。源语言、目标语言和双语模式仅在当前会话生效。每次启动加载项时，源语言重置为韩语，目标语言重置为简体中文，双语模式关闭。可在功能区手动选择「自动检测」。

## 2.3.19 短文本上下文

普通正文整段翻译，译后映射格式。预算内相邻同语种段落共用上下文。仅同一表头行内连续的同语种短标签合组，每项少于 20 个字符，每组最多 8 项，正文连同分隔符最多 160 个字符。分隔符校验失败时逐项重译。两次校验失败保留整段原文，双语模式不追加失败段。单词只给一个译项，模型列出多个备选或附原词释义时重试。自动检测时保留 F/Chip、W/Bond 等技术缩写的完整拼写。

## 2.3.19 术语表

三端共用 `settings.json` 的 `Glossary` 字段。每行左侧为原词，右侧为译名。支持半角或全角等号、箭头（`→`、`->`、`=>`）、制表符、冒号和两列逗号分隔文本。可带 `source=target` 或 `原词=译名` 表头。反向翻译需要另写一行。术语跨多个字符格式时，按原格式所占比例分配译文字元。

在「翻译服务设置 → 术语表」中每行填写一组 `原词=译名`。例如，韩译中时可填写 `모바일=Mobile` 和 `모듈=Module`。独立术语在本地替换。模型看到完整原句及命中的词对。匹配忽略大小写，重复定义以最后一条有效记录为准，重叠时优先匹配同一位置的最长原词。右列的等号属于译名。仅有效词表中命中的词对强制逐字使用右列译名，保留大小写及出现次数。自定义指令按原文发送。

## 2.3.9 安全修复

- Excel 替换与双语翻译通过共享字面文本 helper 写回，避免模型输出成为公式。
- Chat 响应最多 8 MiB 实际字节/累计字符，图片响应最多 16 MiB 实际字节；错误响应同样受限。
- 翻译设置和 Chat 设置保存时，公网 HTTP 携带 API Key 会明确警告明文传输风险，默认选择不保存。localhost、私有网段、链路本地和仅解析到本地地址的局域网域名不弹该警告。
- 图片最多处理前 512 个区域；超出部分显示丢弃数量及待检查提示，结果窗保持打开供确认。Word / Excel / PowerPoint 的 OCR 和图片翻译写回逐条检查取消。

## 构建与测试

在此分支根目录执行：

```powershell
./build.ps1 -Configuration Release
dotnet test tests/OfficeTranslate.Tests/OfficeTranslate.Tests.csproj -c Release --no-build --no-restore --filter 'FullyQualifiedName~PromptEchoTests|FullyQualifiedName~MixedParagraphFallbackTests|FullyQualifiedName~SourceLanguageProtectorTests|FullyQualifiedName~HostWritebackTests|FullyQualifiedName~WordShapeTextSelectionTests|FullyQualifiedName~PowerPointOcrSelectionTests|FullyQualifiedName~ExcelParallelCellsTests|FullyQualifiedName~SecurityExcelWritebackTests|FullyQualifiedName~FunctionParameterTests|FullyQualifiedName~ParallelTranslationTransportTests|FullyQualifiedName~ChatPaneActivationTests|FullyQualifiedName~OcrShapeTextSelectionTests|FullyQualifiedName~RussianWordsCommitOnlyAfterAllChunks|FullyQualifiedName~OversizeSingleBlock_ExistingClientSplitting_WholeBlockCommitOrFailure' --logger 'trx;LogFileName=focused-2321.trx' --results-directory TestResults
dotnet test OfficeTranslate.Word.sln -c Release --no-build --no-restore --logger 'trx;LogFileName=full-2321.trx' --results-directory TestResults
```

全量测试包含真实窗口、键盘、剪贴板及 Excel COM 集成用例，须在已登录的交互桌面运行。不要通过过滤或跳过测试来声称全量通过。

`VERSION.txt`、三宿主 AssemblyVersion / FileVersion、Core Version 均为 **2.3.21.0**。WiX 的 ProductVersion 和 COM 注册版本由构建脚本读取同一版本文件。

## 功能使用

Word / Excel / PowerPoint 共用 Chat 面板，功能组为「翻译 / 总结 / 改写 / Chat 设置」。翻译直接使用翻译服务当前目标语言，选中优先，否则读取全文。Chat 提示词可编辑并持久化；「使用翻译设置」控制是否追加风格、额外要求和术语表。

Question / Rewrite / Translate 完成后可确认替换选中或插入下方；Summarize 仅插入开头。所有模式在发送开始时清空输入框，完成回调保留下一条草稿。CJK 清理保留韩文间距、中英/中数边界、换行及代码。

合并、正式包构建、安装、发布及邮件发送均由后续独立核验流程执行。
