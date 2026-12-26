// Lets a test call Meridian's COM class without Windows: one call per line, as JSON, such as ["WaitForRun", "id", 100].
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
