using System;
using System.IO;

public static class Paths
{
    public static string LogDirectory =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "RED");

    public static string LogFilePath => Path.Combine(LogDirectory, "log.txt");
}