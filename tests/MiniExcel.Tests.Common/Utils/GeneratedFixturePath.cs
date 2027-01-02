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

using System.Collections.Concurrent;
using System.Security.Cryptography;
using System.Text;

namespace Apache.Luovell.Tests.Common.Utils;

internal static class GeneratedFixturePath
{
    private static readonly ConcurrentDictionary<string, Lazy<string>> Paths = new(StringComparer.Ordinal);
    private static readonly string Root = Path.Combine(
        Path.GetTempPath(),
        $"luovell-fixtures-{Environment.ProcessId}-{ProcessStartTicks():x}");

    public static string GetOrCreate(string fixtureName, Action<string> create)
    {
        var normalizedName = fixtureName.Replace('\\', '/');
        return Paths.GetOrAdd(
                normalizedName,
                name => new Lazy<string>(
                    () => Create(name, create),
                    LazyThreadSafetyMode.ExecutionAndPublication))
            .Value;
    }

    private static string Create(string fixtureName, Action<string> create)
    {
        Directory.CreateDirectory(Root);
        AppDomain.CurrentDomain.ProcessExit -= DeleteRoot;
        AppDomain.CurrentDomain.ProcessExit += DeleteRoot;

        var name = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(fixtureName)))
            .ToLowerInvariant();
        var path = Path.Combine(Root, $"{name}.xlsx");
        try
        {
            create(path);
            return path;
        }
        catch
        {
            File.Delete(path);
            throw;
        }
    }

    private static long ProcessStartTicks()
    {
        try
        {
            return System.Diagnostics.Process.GetCurrentProcess().StartTime.Ticks;
        }
        catch
        {
            return DateTime.UtcNow.Ticks;
        }
    }

    private static void DeleteRoot(object? sender, EventArgs args)
    {
        try
        {
            Directory.Delete(Root, recursive: true);
        }
        catch
        {
            // The fixture process may still have a consumer holding the file open.
        }
    }
}
