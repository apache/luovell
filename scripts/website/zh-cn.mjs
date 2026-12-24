/*
 * Licensed to the Apache Software Foundation (ASF) under one
 * or more contributor license agreements. See the NOTICE file
 * distributed with this work for additional information
 * regarding copyright ownership. The ASF licenses this file
 * to you under the Apache License, Version 2.0 (the
 * "License"); you may not use this file except in compliance
 * with the License. You may obtain a copy of the License at
 *
 *   http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing,
 * software distributed under the License is distributed on an
 * "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY
 * KIND, either express or implied. See the License for the
 * specific language governing permissions and limitations
 * under the License.
 */

export const chrome = {
  Docs: '文档',
  Blog: '博客',
  Download: '下载',
  Community: '社区',
  Languages: '语言',
  Menu: '菜单',
  Foundation: '基金会',
  License: '许可证',
  Events: '活动',
  Privacy: '隐私',
  Security: '安全',
  Sponsorship: '赞助',
  Thanks: '致谢',
  'Code of Conduct': '行为准则'
}

export const groupTitles = ['开始使用', 'Excel', 'Word', 'PDF', '参考']

export const docs = {
  '': ['简介', `
## 能做什么

Apache Luovell（孵化中）是一个 .NET 文档处理库，支持流式读写 XLSX 和 CSV、填充 DOCX 模板，以及将受支持的 Office 文件转换为 PDF。

| 模块 | 用途 | 起点 |
| --- | --- | --- |
| Excel | 查询、导出、填充模板 | [Excel 概览](@docs/excel/) |
| Word | 从模板生成 DOCX | [Word 模板](@docs/word/) |
| PDF | 将 Office 文件转换为 PDF | [PDF 转换](@docs/pdf/) |

## 开始使用

从 [安装和快速开始](@docs/quick-start/) 入手，也可以查看 [统一 API 预览](@docs/unified-api/) 了解新入口。`],
  'unified-api': ['统一 API 预览', `
## 新入口

[统一 API 变更](https://github.com/apache/luovell/pull/1625) 引入 \`Apache.Luovell.Luovell\` 类，并通过 \`Excel\`、\`Word\` 和 \`Pdf\` 提供各模块入口。示例需要包含该变更的构建，不能假定已发布版本支持此 API。

\`\`\`csharp
using System.Collections.Generic;
using Apache.Luovell;

var rows = new[] { new { Name = "Ada", Score = 42 } };
Luovell.Excel.SaveAs("data.xlsx", rows);
var importedRows = Luovell.Excel.Query("data.xlsx", useHeaderRow: true);

var values = new Dictionary<string, object> { ["title"] = "Monthly report" };
Luovell.Word.SaveAsByTemplate("report.docx", "template.docx", values);
Luovell.Pdf.ConvertToPdf("report.docx", "report.pdf");
\`\`\`

旧入口仍可供现有代码使用。新入口可用后，按项目需要逐步迁移。`],
  'quick-start': ['Excel 快速开始', `
## 安装

以下示例使用现有的 \`MiniExcelV2\` API。

\`\`\`sh
dotnet add package MiniExcel
\`\`\`

## 导入和导出

\`\`\`csharp
using System;
using MiniExcelLib;
using MiniExcelLib.OpenXml;

var importer = MiniExcelV2.Importers.GetOpenXmlImporter();
foreach (var row in importer.Query("input.xlsx", hasHeaderRow: true))
{
    Console.WriteLine(row.Name);
}

var exporter = MiniExcelV2.Exporters.GetOpenXmlExporter();
var rows = new[] { new { Name = "Ada", Score = 42 } };
exporter.Export("output.xlsx", rows);
\`\`\`

处理 CSV 时改用 \`GetCsvImporter()\` 和 \`GetCsvExporter()\`。`],
  excel: ['Excel 概览', `
## 流式处理

Excel 模块可以逐行处理数据，而不必先将整个工作簿装入内存。可将结果映射为自定义类型，也可按动态对象读取。

- [查询与导入](@docs/excel/import/)
- [创建与导出](@docs/excel/export/)
- [填充模板](@docs/excel/templates/)
- [CSV](@docs/excel/csv/)`],
  'excel/import': ['查询与导入', `
## 读取动态行

使用 \`hasHeaderRow: true\` 时，动态属性名来自首行标题；否则使用列字母。查询返回可枚举结果，适合按行消费。

\`\`\`csharp
var importer = MiniExcelV2.Importers.GetOpenXmlImporter();
var rows = importer.Query("input.xlsx", hasHeaderRow: true, sheetName: "Sheet1");
\`\`\`

## 映射为自定义类型

调用 \`Query<T>()\` 将行映射为对象。使用 \`QueryAsync()\` 时，可以通过 \`await foreach\` 异步枚举结果。`],
  'excel/export': ['创建与导出', `
## 导出集合

可以导出匿名类型、强类型或字典集合。也可以将文件路径换成输出流。

\`\`\`csharp
var exporter = MiniExcelV2.Exporters.GetOpenXmlExporter();
var rows = new[] { new { Name = "Ada", Score = 42 } };
exporter.Export("output.xlsx", rows);
\`\`\`

如需异步写入，调用 \`ExportAsync()\`。`],
  'excel/templates': ['填充 Excel 模板', `
## 准备模板

在 Excel 单元格中放置占位符，例如 \`{{title}}\`，并传入包含同名属性或键的数据。对集合使用项目字段占位符，让模板根据数据向下展开。建议先用少量数据验证公式、图片和格式。

详见 [属性与配置](@docs/excel/configuration/) 和 [常见问题](@docs/faq/)。`],
  'excel/editing': ['编辑工作簿', `
## 编辑现有文件

对于已经存在的 XLSX 工作簿，使用 Excel 编辑器而不是重新导出整个数据集。对于保存和覆盖选项，请查阅页面下方的英文参考。`],
  'excel/configuration': ['属性与配置', `
## 控制列映射

使用列属性指定列名、列索引、格式和宽度，或忽略某个属性。若要在运行时选择列名和顺序，可使用动态列配置。`],
  'excel/mapping': ['Fluent 单元格映射', `
## 映射属性和集合

在需要把对象属性绑定到特定单元格，或把集合映射到特定区域时，可以使用 Fluent Cell Mapping。读取、写入和模板映射的完整配置示例见英文参考。`],
  'excel/csv': ['CSV', `
## 选择 CSV 提供程序

CSV 与 XLSX 使用不同的导入和导出提供程序。通过 CSV 配置可指定分隔符、编码和换行符。

\`\`\`csharp
var importer = MiniExcelV2.Importers.GetCsvImporter();
var rows = importer.Query("data.csv", hasHeaderRow: true);
\`\`\``],
  'excel/other': ['其他 Excel 功能', `
## 格式转换与工作表信息

可以在 CSV 和 XLSX 之间转换，或者获取工作表名称、尺寸和表数据。将 XLSX 转为 PDF 时，请参阅 [PDF 转换](@docs/pdf/)。`],
  word: ['Word 模板', `
## 生成 DOCX

先在模板中放入 \`{{title}}\` 等占位符，再传入同名的应用数据。输出沿用模板的格式。

\`\`\`sh
dotnet add package MiniWord
\`\`\`

\`\`\`csharp
using System.Collections.Generic;
using MiniSoftware;

var values = new Dictionary<string, object> { ["title"] = "Monthly report" };
MiniWord.SaveAsByTemplate("report.docx", "template.docx", values);
\`\`\`

新入口请参阅 [统一 API 预览](@docs/unified-api/)。`],
  pdf: ['PDF 转换', `
## 将 Office 文件转成 PDF

支持将 XLSX、DOCX 和 PPTX 转为 PDF，无需安装 Microsoft Office。

\`\`\`sh
dotnet add package MiniPdf
\`\`\`

\`\`\`csharp
using MiniSoftware;

MiniPdf.ConvertToPdf("report.docx", "report.pdf");
\`\`\`

流输入输出、工作表选择和页面布局的细节见英文参考。`],
  releases: ['发行与升级', `
## 从旧版升级

请先阅读 [从 1.x 升级到 2.x](https://github.com/apache/luovell/blob/master/V2-Upgrade-Notes.md)，再按需调整导入和导出调用。

有关当前分发渠道，请查看 [下载页](@docs/download/)。`],
  performance: ['性能', `
## 在实际数据上验证

逐行枚举可避免将整个查询结果一次性载入内存。比较性能时，尽量使用相同的文件、运行环境和参数。基准项目和结果见 [基准测试仓库](https://github.com/mini-software/MiniExcel.Benchmarks)。`],
  faq: ['Excel 常见问题', `
## 标题和实体属性名不一致

使用列映射属性给属性指定工作表中的标题。详见 [属性与配置](@docs/excel/configuration/)。

## 可以横向填充模板集合吗？

目前集合模板按行向下填充，不支持从左向右展开。

## 导出时可以覆盖文件吗？

默认不会覆盖已有文件。需要覆盖时，请显式启用导出 API 的覆盖选项。`]
}

export const sitePages = [
  ['', 'Apache Luovell（孵化中）', '面向 .NET 的文档处理库。读写电子表格、填充 Word 模板，以及将 Office 文件转换为 PDF。', `
      <section><h2>开始使用</h2><ul>
        <li><a href="docs/">浏览中文文档</a></li>
        <li><a href="docs/download/">查看下载与安装方式</a></li>
        <li><a href="docs/unified-api/">预览统一 API</a></li>
      </ul></section>
      <section><h2>按模块浏览</h2><ul>
        <li><a href="docs/excel/">Excel：流式读取、导出和模板</a></li>
        <li><a href="docs/word/">Word：用应用数据填充 DOCX 模板</a></li>
        <li><a href="docs/pdf/">PDF：转换受支持的 Office 文件</a></li>
      </ul></section>`],
  ['blog', '博客', 'Apache Luovell（孵化中）的项目动态。', `
      <article><h2>预览统一 Luovell API</h2>
        <p>通过一个入口使用 Excel、Word 和 PDF 模块。预览指南说明了新接口与现有用法的关系。</p>
        <a href="../docs/unified-api/">阅读统一 API 预览</a>
      </article>`],
  ['docs/download', '下载', '安装面向 .NET 的 Apache Luovell，处理电子表格、Word 模板和 PDF 文件。', `
      <section><h2>ASF 源码发行</h2>
        <p>目前 ASF 分发目录尚未列出 Apache Luovell（孵化中）的源码发行。正式发行后，本页将提供源码包、签名、校验和及发行说明链接。</p>
        <p>参阅 <a href="https://www.apache.org/info/verification.html">Apache 软件发行验证指南</a>。</p>
      </section>
      <section><h2>NuGet 包</h2>
        <p>NuGet 包和历史 GitHub 版本不同于 ASF 源码发行。请按已安装的包版本选择对应指南。</p>
        <ul>
          <li><a href="https://www.nuget.org/packages/Apache.Luovell">Apache.Luovell NuGet 包</a></li>
          <li><a href="../quick-start/">Excel 安装与快速开始</a></li>
          <li><a href="../word/">Word 模块安装</a></li>
          <li><a href="../pdf/">PDF 模块安装</a></li>
        </ul>
      </section>
      <section><h2>发行历史</h2>
        <p>查看 <a href="https://github.com/apache/luovell/releases">GitHub 发行记录</a>及<a href="../releases/">升级指南</a>。</p>
      </section>`],
  ['community', '社区', '在 Apache Luovell（孵化中）社区提问、报告问题和参与贡献。', `
      <section><h2>邮件列表</h2><p>请在公开开发列表提问和讨论提案，建议先订阅再发信。</p><ul>
        <li><a href="mailto:dev@luovell.apache.org">发送到开发邮件列表</a> · <a href="mailto:dev-subscribe@luovell.apache.org">订阅</a> · <a href="mailto:dev-unsubscribe@luovell.apache.org">退订</a> · <a href="https://lists.apache.org/list.html?dev@luovell.apache.org">归档</a></li>
        <li>提交通知（只读） · <a href="mailto:commits-subscribe@luovell.apache.org">订阅</a> · <a href="mailto:commits-unsubscribe@luovell.apache.org">退订</a> · <a href="https://lists.apache.org/list.html?commits@luovell.apache.org">归档</a></li>
      </ul></section>
      <section><h2>参与贡献</h2><ul>
        <li><a href="https://github.com/apache/luovell/issues">报告问题</a></li>
        <li><a href="https://github.com/apache/luovell/blob/master/CONTRIBUTING.md">贡献指南</a></li>
        <li><a href="https://www.apache.org/foundation/policies/conduct.html">ASF 行为准则</a></li>
      </ul></section>
      <section><h2>报告安全问题</h2><p>请勿通过公开邮件列表或问题跟踪器披露疑似漏洞，请遵循 <a href="https://www.apache.org/security/">ASF 安全报告指引</a>。</p></section>`]
]
