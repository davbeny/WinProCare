using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;

namespace WinProCare
{
    public sealed class SizedPath
    {
        public SizedPath(string path, long bytes) { Path = path; Bytes = bytes; }
        public string Path { get; private set; }
        public long Bytes { get; private set; }
    }

    public sealed class ScanResult
    {
        public SizedPath[] Folders;
        public SizedPath[] Files;
        public int FileCount;
        public int Inaccessible;
        public bool Cancelled;
    }

    // Single pass, read only. Junctions and symbolic links are never followed.
    public static class DiskScanner
    {
        private sealed class Node
        {
            public DirectoryInfo Info;
            public Node Parent;
            public long Bytes;
        }

        private static int BySizeDescending(SizedPath a, SizedPath b) { return b.Bytes.CompareTo(a.Bytes); }

        private static void Trim(List<SizedPath> list, int top)
        {
            list.Sort(BySizeDescending);
            if (list.Count > top) list.RemoveRange(top, list.Count - top);
        }

        public static ScanResult Scan(string root, int top, IDictionary cancel)
        {
            var result = new ScanResult();
            var files = new List<SizedPath>();
            var nodes = new List<Node>();
            var pending = new Stack<Node>();
            pending.Push(new Node { Info = new DirectoryInfo(root) });
            while (pending.Count > 0)
            {
                if (cancel != null && Convert.ToBoolean(cancel["Requested"])) { result.Cancelled = true; break; }
                Node node = pending.Pop();
                nodes.Add(node);
                try
                {
                    foreach (FileSystemInfo entry in node.Info.EnumerateFileSystemInfos())
                    {
                        if ((entry.Attributes & FileAttributes.ReparsePoint) != 0) continue;
                        var directory = entry as DirectoryInfo;
                        if (directory != null) { pending.Push(new Node { Info = directory, Parent = node }); continue; }
                        long length = ((FileInfo)entry).Length;
                        node.Bytes += length;
                        result.FileCount++;
                        files.Add(new SizedPath(entry.FullName, length));
                        if (files.Count >= 5000) Trim(files, top);
                    }
                }
                catch (UnauthorizedAccessException) { result.Inaccessible++; }
                catch (IOException) { result.Inaccessible++; }
                catch (System.Security.SecurityException) { result.Inaccessible++; }
            }
            // Children were always added after their parent: walk backwards to accumulate.
            var folders = new List<SizedPath>();
            for (int i = nodes.Count - 1; i > 0; i--)
            {
                nodes[i].Parent.Bytes += nodes[i].Bytes;
                folders.Add(new SizedPath(nodes[i].Info.FullName, nodes[i].Bytes));
            }
            Trim(folders, top);
            Trim(files, top);
            result.Folders = folders.ToArray();
            result.Files = files.ToArray();
            return result;
        }
    }
}
