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

/// <summary>Groups the first column of a filled template range and sums the second column.</summary>
public sealed class OpenXmlPivotTable
{
    /// <summary>Name of the worksheet containing the filled data.</summary>
    public string SourceSheet { get; set; } = string.Empty;

    /// <summary>Two-column A1 range including the header row, for example A1:B4.</summary>
    public string SourceRange { get; set; } = string.Empty;

    /// <summary>Report worksheet name. Defaults to the source worksheet. A missing destination sheet is created.</summary>
    public string? DestinationSheet { get; set; }

    /// <summary>Top-left cell of the report, for example D2.</summary>
    public string DestinationCell { get; set; } = string.Empty;
}
