using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PowerPanes.Setup
{
    /// <summary>One class PowerPoint creates by name, and so one that has to be registered.</summary>
    internal sealed class ComClass
    {
        internal string ProgId;
        internal string Clsid;
        internal string Class;

        /// <summary>A task pane, which Office only hosts if it is registered as a control.</summary>
        internal bool IsControl;
    }

    /// <summary>
    /// The add-in carried inside this exe.
    ///
    /// WHAT TO REGISTER IS READ FROM THE DLL ITSELF, not from a list. There used to be a
    /// table of names and GUIDs beside the scripts, and it drifted from the code once: two of
    /// the four panes were never uninstalled. The [Guid] and [ProgId] attributes are what
    /// PowerPoint will ask for, so they are the only list there is now, and a fifth pane
    /// needs nothing changed here.
    /// </summary>
    internal sealed class Payload
    {
        internal const string DllName = "PowerPanes.AddIn.dll";
        internal const string PdbName = "PowerPanes.AddIn.pdb";

        internal readonly byte[] Dll = Resource(DllName);
        internal readonly byte[] Pdb = Resource(PdbName);
        internal readonly string AssemblyName;
        internal readonly Version Version;
        internal readonly List<ComClass> Classes = new List<ComClass>();

        internal Payload()
        {
            Assembly assembly = Assembly.Load(Dll);
            AssemblyName = assembly.GetName().FullName;
            Version = assembly.GetName().Version;

            foreach (Type type in assembly.GetExportedTypes())
            {
                var progId = (ProgIdAttribute)Attribute.GetCustomAttribute(type, typeof(ProgIdAttribute));
                if (progId == null || string.IsNullOrEmpty(progId.Value)) continue;
                Classes.Add(new ComClass
                {
                    ProgId = progId.Value,
                    Clsid = type.GUID.ToString("B").ToUpperInvariant(),
                    Class = type.FullName,
                    IsControl = typeof(Control).IsAssignableFrom(type)
                });
            }
            if (Classes.Count == 0) throw new InvalidOperationException("The add-in inside this installer has nothing to register.");
        }

        internal static byte[] Resource(string name)
        {
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
            using (var copy = new MemoryStream())
            {
                if (stream == null) throw new InvalidOperationException("This installer is missing " + name + ".");
                stream.CopyTo(copy);
                return copy.ToArray();
            }
        }
    }
}
