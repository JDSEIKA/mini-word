using System;
using WordPadClone.Util;

internal static class P
{
    private static void Main()
    {
        if (!UpdateChecker.IsNewer("v0.0.30-beta", "v0.0.31-beta"))
            throw new Exception("newer patch not detected");
        if (!UpdateChecker.IsNewer("v0.0.9-beta", "v0.1.0-beta"))
            throw new Exception("newer minor not detected");
        if (UpdateChecker.IsNewer("v0.0.31-beta", "v0.0.30-beta"))
            throw new Exception("older version detected as newer");
        if (UpdateChecker.IsNewer("v0.0.31-beta", "v0.0.31-beta"))
            throw new Exception("same version detected as newer");
        if (UpdateChecker.IsNewer("v0.0.31-beta", "invalid"))
            throw new Exception("invalid version accepted");
        Console.WriteLine("UPDATE_CHECK_SMOKE=PASS");
    }
}
