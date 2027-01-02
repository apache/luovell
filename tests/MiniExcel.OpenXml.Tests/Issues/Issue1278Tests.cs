// Licensed to the Apache Software Foundation (ASF) under one
// or more contributor license agreements.  See the NOTICE file
// distributed with this work for additional information
// regarding copyright ownership.  The ASF licenses this file
// to you under the Apache License, Version 2.0 (the
// "License"); you may not use this file except in compliance
// with the License.  You may obtain a copy of the License at
//
//   http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing,
// software distributed under the License is distributed on an
// "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY
// KIND, either express or implied.  See the License for the
// specific language governing permissions and limitations
// under the License.

using Apache.Luovell.Tests.Common.Utils;

namespace Apache.Luovell.OpenXml.Tests.Issues;

/// <summary>
/// Issue #1278: a dictionary template placeholder whose key contains a dot, such as {{A1.1}} for an
/// "A1.1" entry, was not replaced. The expression was split on '.' before the dictionary lookup, so
/// only "A1" was ever looked up. The full expression is now tried as a key first, falling back to
/// dotted property-path resolution when there is no such entry.
/// </summary>
public class Issue1278Tests
{
    private readonly OpenXmlImporter _importer = MiniExcelV2.Importers.GetOpenXmlImporter();
    private readonly OpenXmlExporter _exporter = MiniExcelV2.Exporters.GetOpenXmlExporter();
    private readonly OpenXmlTemplater _templater = MiniExcelV2.Templaters.GetOpenXmlTemplater();

    private class Company
    {
        public string Name { get; set; } = "Acme";
    }

    // a sheet with the header row H1, H2, ... and below it one row with the given cells
    private AutoDeletingPath CreateTemplate(params string[] cells)
    {
        var row = new Dictionary<string, object>();
        for (var i = 0; i < cells.Length; i++)
            row[$"H{i + 1}"] = cells[i];

        var template = AutoDeletingPath.Create();
        _exporter.Export(template.FilePath, new[] { row });
        return template;
    }

    private List<object?[]> Fill(string templatePath, Dictionary<string, object> value)
    {
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.FilePath, templatePath, value);
        return _importer.Query(path.FilePath)
            .Cast<IDictionary<string, object?>>()
            .Select(row => row.Values.ToArray())
            .ToList();
    }

    [Fact]
    public void DottedDictionaryKey_IsReplaced()
    {
        using var template = CreateTemplate("{{A1.1}}", "{{Points}}", "value: {{A1.1}}", "{{Name}}");

        var rows = Fill(template.FilePath, new Dictionary<string, object>
        {
            ["A1.1"] = "Jack",
            ["Points"] = 123,
            ["Name"] = "Lisa"
        });

        Assert.Equal(["Jack", 123d, "value: Jack", "Lisa"], rows[1]);
    }

    [Fact]
    public async Task DottedDictionaryKey_IsReplaced_Async()
    {
        using var template = CreateTemplate("{{A1.1}}");
        using var path = AutoDeletingPath.Create();

        await _templater.FillTemplateAsync(path.FilePath, template.FilePath,
            new Dictionary<string, object> { ["A1.1"] = "Jack" });

        var rows = _importer.Query(path.FilePath)
            .Cast<IDictionary<string, object?>>()
            .Select(row => row.Values.ToArray())
            .ToList();
        Assert.Equal(["Jack"], rows[1]);
    }

    [Fact]
    public void DottedDictionaryKey_TakesPrecedenceOverNestedPath()
    {
        using var template = CreateTemplate("{{Company.Name}}");

        var rows = Fill(template.FilePath, new Dictionary<string, object>
        {
            ["Company"] = new Company(),
            ["Company.Name"] = "from the dotted key"
        });

        Assert.Equal(["from the dotted key"], rows[1]);
    }

    [Fact]
    public void NestedPath_StillResolvesWhenThereIsNoDottedKey()
    {
        using var template = CreateTemplate("{{Company.Name}}");

        var rows = Fill(template.FilePath, new Dictionary<string, object>
        {
            ["Company"] = new Company()
        });

        Assert.Equal(["Acme"], rows[1]);
    }
}
