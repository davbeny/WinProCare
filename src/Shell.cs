using System;
using System.IO;
using System.Runtime.InteropServices;

namespace WinProCare
{
    public static class Shell
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct Operation
        {
            public IntPtr Window;
            public uint Function;
            public IntPtr From;
            public IntPtr To;
            public ushort Flags;
            [MarshalAs(UnmanagedType.Bool)] public bool Aborted;
            public IntPtr Mappings;
            public IntPtr Title;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern int SHFileOperationW(ref Operation operation);

        // Sends to the Recycle Bin. If Windows cannot keep the item there, it asks before deleting for good.
        public static void Recycle(string path)
        {
            if (IntPtr.Size != 8) throw new PlatformNotSupportedException("64-bit PowerShell is required.");
            const ushort silent = 0x4, noConfirmation = 0x10, allowUndo = 0x40, warnIfPermanent = 0x4000;
            // The list of paths ends with two null characters: one here, one added by the marshaller.
            IntPtr from = Marshal.StringToHGlobalUni(path + "\0");
            try
            {
                var operation = new Operation { Function = 3, From = from, Flags = silent | noConfirmation | allowUndo | warnIfPermanent };
                int code = SHFileOperationW(ref operation);
                if (code != 0) throw new IOException("Windows refused the operation (code " + code + ").");
                if (operation.Aborted) throw new OperationCanceledException("Cancelled.");
            }
            finally { Marshal.FreeHGlobal(from); }
        }
    }
}
