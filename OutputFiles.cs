using System;
using System.IO;

namespace ExcelToPdf
{
    internal static class OutputFiles
    {
        public static string Publish(string temporary, string directory, string baseName, string extension)
        {
            bool isDirectory = extension.Length == 0;
            for (int copy = 1; ; copy++)
            {
                string name = copy == 1 ? baseName : baseName + " (" + copy + ")";
                string destination = Path.Combine(directory, name + extension);
                try
                {
                    if (isDirectory)
                        Directory.Move(temporary, destination);
                    else
                        File.Move(temporary, destination);
                    return destination;
                }
                catch (IOException)
                {
                    if (!File.Exists(destination) && !Directory.Exists(destination))
                        throw;
                }
            }
        }

        public static void RemoveFile(string path)
        {
            try { File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        public static void RemoveFolder(string path)
        {
            try
            {
                if (Directory.Exists(path))
                {
                    foreach (string file in Directory.EnumerateFiles(path))
                        RemoveFile(file);
                    Directory.Delete(path);
                }
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }
}
