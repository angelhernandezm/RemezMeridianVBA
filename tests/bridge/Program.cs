// ============================================================================
// Remez for Excel
// File: Program.cs
// Author: Angel Hernandez (me@angelhernandezm.com)
// Description:
// Lets a test call Meridian's COM class without Windows: one call per line, as
// JSON, such as ["WaitForRun", "id", 100].
//
// License: MIT
// ============================================================================
//
// MIT License
//
// Copyright (c) 2026 Angel Hernandez
//
// Permission is hereby granted, free of charge, to any person obtaining a copy
// of this software and associated documentation files (the "Software"), to deal
// in the Software without restriction, including without limitation the rights
// to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
// copies of the Software, and to permit persons to whom the Software is
// furnished to do so, subject to the following conditions:
//
// The above copyright notice and this permission notice shall be included in all
// copies or substantial portions of the Software.
//
// THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
// IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
// FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
// AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
// LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
// OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
// SOFTWARE.
// ============================================================================

using System.Reflection;
using System.Text.Json;
using Meridian.Interop.Com.Classes;

var service = new MeridianAgentService();
while (Console.ReadLine() is { } line) {
    var call = JsonSerializer.Deserialize<JsonElement[]>(line)!;
    object? result = null;
    string? error = null;
    try {
        var arguments = call.Skip(1).Select(a => a.ValueKind == JsonValueKind.Number ? (object)a.GetInt32() : a.GetString()!).ToArray();
        result = typeof(MeridianAgentService).GetMethod(call[0].GetString()!)!.Invoke(service, arguments);
    } catch (TargetInvocationException problem) {
        error = problem.InnerException!.Message;
    }
    Console.WriteLine(JsonSerializer.Serialize(new { result, error }));
}
