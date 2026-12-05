using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;

namespace WinProCare
{
    public sealed class SizedPath
    {
        public SizedPath(string path, long bytes) { Path = path; Bytes = bytes; }
        public string Path { get; private set; }
        public long Bytes { get; private set; }
    }

    public sealed class DirNode
    {
        internal DirNode(string name, DirNode parent) { Name = name; Parent = parent; }
        public string Name { get; private set; }
        public DirNode Parent { get; private set; }
        public long Bytes { get; internal set; }
        public long Files { get; internal set; }
        internal List<DirNode> Children;
        // Only the biggest files of each folder are kept, to bound memory use.
        internal List<SizedPath> Largest;

        public string FullPath
        {
            get
            {
                if (Parent == null) return Name;
                return System.IO.Path.Combine(Parent.FullPath, Name);
            }
        }
    }

    public sealed class DiskItem
    {
        public string Name { get; internal set; }
        public string Path { get; internal set; }
        public long Bytes { get; internal set; }
        public long Files { get; internal set; }
        public bool IsFolder { get; internal set; }
        public bool IsRest { get; internal set; }
        public DirNode Node { get; internal set; }
    }

    public sealed class ScanResult
    {
        public SizedPath[] Folders;
        public SizedPath[] Files;
        public DirNode Root;
        public int FileCount;
        public int Inaccessible;
        public bool Cancelled;
    }

    // Read only. Junctions and symbolic links are never followed.
    // Several threads call FindFirstFileEx directly: much faster than walking DirectoryInfo objects.
    public static class DiskScanner
    {
        private const int KeptPerFolder = 20;
        private const long KeptMinimum = 1024 * 1024;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct FindData
        {
            public uint Attributes;
            public System.Runtime.InteropServices.ComTypes.FILETIME Created;
            public System.Runtime.InteropServices.ComTypes.FILETIME Accessed;
            public System.Runtime.InteropServices.ComTypes.FILETIME Written;
            public uint SizeHigh;
            public uint SizeLow;
            public uint Reserved0;
            public uint Reserved1;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string Name;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)] public string ShortName;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr FindFirstFileExW(string fileName, int infoLevel, out FindData data, int searchOp, IntPtr filter, int flags);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool FindNextFileW(IntPtr handle, out FindData data);

        [DllImport("kernel32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool FindClose(IntPtr handle);

        private sealed class Work
        {
            public DirNode Node;
            public string Path;
        }

        private sealed class State
        {
            public readonly Stack<Work> Pending = new Stack<Work>();
            public readonly List<SizedPath> Files = new List<SizedPath>();
            public int Active;
            public int FileCount;
            public int Inaccessible;
            public int Top;
            public bool Cancelled;
            public IDictionary Control;
            public Exception Error;
        }

        private static int BySizeDescending(SizedPath a, SizedPath b) { return b.Bytes.CompareTo(a.Bytes); }

        private static void Trim(List<SizedPath> list, int top)
        {
            list.Sort(BySizeDescending);
            if (list.Count > top) list.RemoveRange(top, list.Count - top);
        }

        private static string Extended(string path)
        {
            if (path.StartsWith(@"\\?\")) return path;
            if (path.StartsWith(@"\\")) return @"\\?\UNC\" + path.Substring(2);
            return @"\\?\" + path;
        }

        public static ScanResult Scan(string root, int top, IDictionary cancel)
        {
            string full = Path.GetFullPath(root);
            var rootNode = new DirNode(full, null);
            var state = new State { Top = top, Control = cancel };
            state.Pending.Push(new Work { Node = rootNode, Path = full });

            int count = Math.Max(2, Math.Min(12, Environment.ProcessorCount * 2));
            var threads = new Thread[count];
            for (int i = 0; i < count; i++)
            {
                threads[i] = new Thread(Run) { IsBackground = true };
                threads[i].Start(state);
            }
            foreach (var thread in threads) thread.Join();
            if (state.Error != null) throw new InvalidOperationException(state.Error.Message, state.Error);

            // Parents come before their children in this list: walk backwards to accumulate.
            var nodes = new List<DirNode> { rootNode };
            for (int i = 0; i < nodes.Count; i++)
                if (nodes[i].Children != null) nodes.AddRange(nodes[i].Children);
            for (int i = nodes.Count - 1; i > 0; i--)
            {
                nodes[i].Parent.Bytes += nodes[i].Bytes;
                nodes[i].Parent.Files += nodes[i].Files;
            }
            nodes.RemoveAt(0);
            nodes.Sort(delegate (DirNode a, DirNode b) { return b.Bytes.CompareTo(a.Bytes); });
            var folders = new List<SizedPath>();
            for (int i = 0; i < nodes.Count && i < top; i++) folders.Add(new SizedPath(nodes[i].FullPath, nodes[i].Bytes));
            Trim(state.Files, top);

            return new ScanResult
            {
                Root = rootNode,
                Folders = folders.ToArray(),
                Files = state.Files.ToArray(),
                FileCount = state.FileCount,
                Inaccessible = state.Inaccessible,
                Cancelled = state.Cancelled
            };
        }

        private static void Run(object argument)
        {
            var state = (State)argument;
            while (true)
            {
                Work work;
                lock (state)
                {
                    while (state.Pending.Count == 0 && state.Active > 0 && !state.Cancelled) Monitor.Wait(state);
                    if (state.Control != null && Convert.ToBoolean(state.Control["Requested"])) state.Cancelled = true;
                    if (state.Cancelled || state.Pending.Count == 0) { Monitor.PulseAll(state); return; }
                    work = state.Pending.Pop();
                    state.Active++;
                }
                var children = new List<Work>();
                var files = new List<SizedPath>();
                int found = 0;
                bool denied = false;
                try { denied = !Read(work, children, files, state.Top, out found); }
                catch (Exception error) { lock (state) { state.Error = error; state.Cancelled = true; } }
                lock (state)
                {
                    foreach (var child in children) state.Pending.Push(child);
                    state.Files.AddRange(files);
                    if (state.Files.Count >= 5000) Trim(state.Files, state.Top);
                    state.FileCount += found;
                    if (denied) state.Inaccessible++;
                    if (state.Control != null) state.Control["Files"] = state.FileCount;
                    state.Active--;
                    Monitor.PulseAll(state);
                }
            }
        }

        private static bool Read(Work work, List<Work> children, List<SizedPath> files, int top, out int found)
        {
            found = 0;
            FindData data;
            string pattern = Extended(work.Path).TrimEnd('\\') + @"\*";
            // 1 = basic information only, 2 = large fetch.
            IntPtr handle = FindFirstFileExW(pattern, 1, out data, 0, IntPtr.Zero, 2);
            if (handle == new IntPtr(-1))
            {
                int code = Marshal.GetLastWin32Error();
                return code == 2; // an empty drive root has no entry at all
            }
            var node = work.Node;
            var kept = new List<SizedPath>();
            try
            {
                do
                {
                    if (data.Name == "." || data.Name == "..") continue;
                    if ((data.Attributes & (uint)FileAttributes.ReparsePoint) != 0) continue;
                    string path = Path.Combine(work.Path, data.Name);
                    if ((data.Attributes & (uint)FileAttributes.Directory) != 0)
                    {
                        var child = new DirNode(data.Name, node);
                        if (node.Children == null) node.Children = new List<DirNode>();
                        node.Children.Add(child);
                        children.Add(new Work { Node = child, Path = path });
                        continue;
                    }
                    long length = ((long)data.SizeHigh << 32) | data.SizeLow;
                    node.Bytes += length;
                    node.Files++;
                    found++;
                    files.Add(new SizedPath(path, length));
                    if (files.Count >= 2000) Trim(files, top);
                    if (length >= KeptMinimum)
                    {
                        kept.Add(new SizedPath(path, length));
                        if (kept.Count >= 500) Trim(kept, KeptPerFolder);
                    }
                }
                while (FindNextFileW(handle, out data));
                int last = Marshal.GetLastWin32Error();
                Trim(files, top);
                Trim(kept, KeptPerFolder);
                if (kept.Count > 0) node.Largest = kept;
                return last == 18; // no more files
            }
            finally { FindClose(handle); }
        }

        // Takes a removed entry out of the tree and updates the totals of its parents.
        public static void Forget(DirNode folder, DiskItem item)
        {
            if (item.IsRest) return;
            if (item.IsFolder) folder.Children.Remove(item.Node);
            else folder.Largest.RemoveAll(delegate (SizedPath file) { return file.Path == item.Path; });
            for (DirNode node = folder; node != null; node = node.Parent)
            {
                node.Bytes -= item.Bytes;
                node.Files -= item.Files;
            }
        }

        // Direct content of a folder, biggest first. Small files are grouped in one "rest" entry.
        public static DiskItem[] GetItems(DirNode node)
        {
            var items = new List<DiskItem>();
            long listedBytes = 0;
            long listedFiles = 0;
            if (node.Children != null)
                foreach (var child in node.Children)
                {
                    items.Add(new DiskItem { Name = child.Name, Path = child.FullPath, Bytes = child.Bytes, Files = child.Files, IsFolder = true, Node = child });
                    listedBytes += child.Bytes;
                    listedFiles += child.Files;
                }
            if (node.Largest != null)
                foreach (var file in node.Largest)
                {
                    items.Add(new DiskItem { Name = Path.GetFileName(file.Path), Path = file.Path, Bytes = file.Bytes, Files = 1 });
                    listedBytes += file.Bytes;
                    listedFiles++;
                }
            if (node.Files > listedFiles)
                items.Add(new DiskItem { Name = "", Path = node.FullPath, Bytes = node.Bytes - listedBytes, Files = node.Files - listedFiles, IsRest = true });
            items.Sort(delegate (DiskItem a, DiskItem b) { return b.Bytes.CompareTo(a.Bytes); });
            return items.ToArray();
        }
    }
}
