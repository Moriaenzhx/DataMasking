using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;

namespace dataMasking
{
    // Use the native Explorer folder picker with its address bar and search.
    internal static class FolderPicker
    {
        [ComImport, Guid("42F85136-DB7E-439C-85F1-E4075D135FC8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IFileDialog
        {
            [PreserveSig] int Show(IntPtr owner);
            void SetFileTypes(uint count, IntPtr filters);
            void SetFileTypeIndex(uint index);
            void GetFileTypeIndex(out uint index);
            void Advise(IntPtr events, out uint cookie);
            void Unadvise(uint cookie);
            void SetOptions(uint flags);
            void GetOptions(out uint flags);
            void SetDefaultFolder(IShellItem folder);
            void SetFolder(IShellItem folder);
            void GetFolder(out IShellItem folder);
            void GetCurrentSelection(out IShellItem item);
            void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string name);
            void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string name);
            void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string title);
            void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string label);
            void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string label);
            void GetResult(out IShellItem item);
        }

        [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IShellItem
        {
            void BindToHandler(IntPtr context, ref Guid handler, ref Guid iid, out IntPtr result);
            void GetParent(out IShellItem parent);
            void GetDisplayName(uint format, [MarshalAs(UnmanagedType.LPWStr)] out string name);
        }

        internal static string Choose(Window owner, string title)
        {
            IFileDialog dialog = null;
            IShellItem result = null;
            try
            {
                var type = Type.GetTypeFromCLSID(new Guid("DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7"));
                dialog = (IFileDialog)Activator.CreateInstance(type);
                uint flags;
                dialog.GetOptions(out flags);
                const uint pickFolders = 0x20, fileSystem = 0x40, noRecent = 0x02000000;
                dialog.SetOptions(flags | pickFolders | fileSystem | noRecent);
                dialog.SetTitle(title);
                dialog.SetOkButtonLabel("选择文件夹");
                int hr = dialog.Show(new WindowInteropHelper(owner).Handle);
                if (hr == unchecked((int)0x800704C7)) return null;
                Marshal.ThrowExceptionForHR(hr);
                dialog.GetResult(out result);
                string path;
                result.GetDisplayName(0x80058000, out path);
                return path;
            }
            catch (COMException e)
            {
                MessageBox.Show(owner, "无法打开文件夹选择器。" + e.Message, title, MessageBoxButton.OK, MessageBoxImage.Warning);
                return null;
            }
            finally
            {
                if (result != null) Marshal.ReleaseComObject(result);
                if (dialog != null) Marshal.ReleaseComObject(dialog);
            }
        }
    }
}
