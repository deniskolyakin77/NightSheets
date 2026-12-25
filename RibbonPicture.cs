using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;

// Embed the PNG with /resource:Night32.png,Night32.png in the add-in assembly.
internal static class RibbonPicture
{
    // PICTDESC: the union needs room for a handle and two 32-bit WMF extents.
    [StructLayout(LayoutKind.Sequential, Pack = 4)]
    private struct PictureDesc
    {
        internal int Size, Type;
        internal IntPtr Bitmap;
        internal long PaletteAndPadding;
    }

    [DllImport("oleaut32.dll", ExactSpelling = true)]
    private static extern int OleCreatePictureIndirect(ref PictureDesc desc, ref Guid iid,
        [MarshalAs(UnmanagedType.Bool)] bool own, [MarshalAs(UnmanagedType.IDispatch)] out object picture);
    [DllImport("gdi32.dll")]
    private static extern bool DeleteObject(IntPtr handle);

    internal static object Load()
    {
        using (Stream stream = typeof(RibbonPicture).Assembly.GetManifestResourceStream("Night32.png"))
        {
            if (stream == null) throw new InvalidOperationException("Missing Night32.png");
            using (Bitmap source = new Bitmap(stream))
            {
                Guid iid = new Guid("7BF80981-BF32-101A-8BBB-00AA00300CAB"); // IPictureDisp
                PictureDesc desc = new PictureDesc();
                desc.Size = Marshal.SizeOf(typeof(PictureDesc));
                desc.Type = 1; // PICTYPE_BITMAP
                // Explicit transparent black prevents light fringes on the dark ribbon.
                desc.Bitmap = source.GetHbitmap(Color.FromArgb(0, 0, 0, 0));
                try
                {
                    object picture;
                    Marshal.ThrowExceptionForHR(OleCreatePictureIndirect(ref desc, ref iid, true, out picture));
                    desc.Bitmap = IntPtr.Zero; // OLE owns the HBITMAP.
                    return picture;
                }
                finally { if (desc.Bitmap != IntPtr.Zero) DeleteObject(desc.Bitmap); }
            }
        }
    }
}
