using System;
using System.Linq;
using System.Reflection;

namespace ExcelMedic;

static class Program
{
    static int Main(string[] args)
    {
        int failures = 0, executed = 0;
        foreach (var type in typeof(Program).Assembly.GetTypes().OrderBy(t => t.Name))
        {
            if (!type.Name.EndsWith("Tests") || (args.Length > 0 && !args.Contains(type.Name))) continue;
            var entry = type.GetMethod("Run", BindingFlags.Static | BindingFlags.Public);
            if (entry == null) continue;
            try
            {
                entry.Invoke(null, null);
                Console.WriteLine("PASS " + type.Name);
            }
            catch (Exception ex)
            {
                failures++;
                Console.Error.WriteLine("FAIL " + type.Name + " " + (ex.InnerException ?? ex));
            }
            executed++;
        }
        Console.WriteLine($"{executed} suites, {failures} failed.");
        return executed > 0 && failures == 0 ? 0 : 1;
    }
}
