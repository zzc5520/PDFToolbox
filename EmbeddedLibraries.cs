using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;

namespace ExcelToPdf
{
    internal static class EmbeddedLibraries
    {
        private static readonly Dictionary<string, Assembly> Loaded =
            new Dictionary<string, Assembly>(StringComparer.OrdinalIgnoreCase);

        public static void Register()
        {
            AppDomain.CurrentDomain.AssemblyResolve += delegate(object sender, ResolveEventArgs args)
            {
                var requested = new AssemblyName(args.Name);
                string resource = "ExcelToPdf.Libraries." + requested.Name + ".dll";
                lock (Loaded)
                {
                    Assembly assembly;
                    if (Loaded.TryGetValue(requested.Name, out assembly))
                        return assembly;

                    using (Stream source = typeof(EmbeddedLibraries).Assembly.GetManifestResourceStream(resource))
                    {
                        if (source == null)
                            return null;
                        using (var bytes = new MemoryStream())
                        {
                            source.CopyTo(bytes);
                            assembly = Assembly.Load(bytes.ToArray());
                            Loaded.Add(requested.Name, assembly);
                            return assembly;
                        }
                    }
                }
            };
        }
    }
}
