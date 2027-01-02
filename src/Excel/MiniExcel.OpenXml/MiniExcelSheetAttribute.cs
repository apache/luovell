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

namespace Apache.Luovell.OpenXml;

[AttributeUsage(AttributeTargets.Class)]
public class MiniExcelSheetAttribute : Attribute
{
    public string? Name { get; set; }
    public SheetState State { get; set; } = SheetState.Visible;
}

public class DynamicExcelSheetAttribute(string key) : MiniExcelSheetAttribute
{
    public string Key { get; set; } = key;

    /// <summary>
    /// Column mappings for this sheet during export. A null value inherits the workbook's
    /// <see cref="MiniExcelBaseConfiguration.DynamicColumns" />. An empty array restores the default mappings.
    /// For an <see cref="IDataReader" /> with <see cref="MiniExcelBaseConfiguration.UseOnlyDynamicColumns" />
    /// set to <see langword="true" />, an empty array exports no columns.
    /// </summary>
    public DynamicExcelColumn[]? DynamicColumns { get; set; }
}
