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

namespace Apache.Luovell.OpenXml.Helpers;

internal static partial class XmlHelper
{
#if NET
    [GeneratedRegex("_(?=x[\\dA-Fa-f]{4}_)", RegexOptions.Compiled)] private static partial Regex X4LRegexImpl();
    private static readonly Regex X4LRegex = X4LRegexImpl();
    
    [GeneratedRegex("_(X[\\dA-Fa-f]{4})_", RegexOptions.Compiled)] private static partial Regex UppercaseX4LRegexImpl();
    private static readonly Regex UppercaseX4LRegex = UppercaseX4LRegexImpl();
#else
    private static readonly Regex X4LRegex = new("_(?=x[\\dA-Fa-f]{4}_)", RegexOptions.Compiled);
    private static readonly Regex UppercaseX4LRegex = new("_(X[\\dA-Fa-f]{4})_", RegexOptions.Compiled);
#endif

    public static string? EncodeString(string? value)
    {
        if (value is null or "")
            return value;

        // Escape the underscore of every _xHHHH_, including a shared one in _x0041_x0042_.
        if (value.Contains("_x"))
            value = X4LRegex.Replace(value, "_x005F_");

        // Most values can be passed straight to the XML writer. Only copy text that needs Excel escapes.
        StringBuilder? encoded = null;
        for (var i = 0; i < value.Length; i++)
        {
            var ch = value[i];
            if (char.IsSurrogatePair(value, i))
            {
                encoded?.Append(value, i, 2);
                i++;
                continue;
            }
            if (ch != '\r' && XmlConvert.IsXmlChar(ch))
            {
                encoded?.Append(ch);
                continue;
            }

            // XML parsers normalize raw CR and CRLF to LF.
            encoded ??= new StringBuilder(value.Length).Append(value, 0, i);
            encoded.Append(ch == '\r' ? "_x000D_" : XmlConvert.EncodeName(ch.ToString()));
        }

        return encoded?.ToString() ?? value;
    }

    public static string? DecodeString(string? decodeStr)
    {
        if (string.IsNullOrEmpty(decodeStr))
            return string.Empty;

        decodeStr = UppercaseX4LRegex.Replace(decodeStr, "_x005F_$1_");
        return XmlConvert.DecodeName(decodeStr);
    }
    
    /// <summary>
    /// Excel drops leading and trailing blanks (spaces, tabs, line breaks) from a &lt;t&gt; without xml:space="preserve".
    /// </summary>
    public static bool HasLeadingOrTrailingWhiteSpace(string? text)
        => text is { Length: > 0 } && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[text.Length - 1]));

    public static string MinifyXml(string xml) => xml
        .Replace("\r", "")
        .Replace("\n", "")
        .Replace("\t", "")
        .Trim();

    /// <summary>
    /// Encode to XML (special characteres: &apos; &quot; &gt; &lt; &amp;)
    /// </summary>
    public static string EncodeXml(string? value) => EncodeString(value)
        ?.Replace("&", "&amp;")
        .Replace("<", "&lt;")
        .Replace(">", "&gt;")
        .Replace("\"", "&quot;")
        .Replace("'", "&apos;") ?? "";
}
