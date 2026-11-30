# Draws installer\setup.ico (the icon of the installer and of Uninstall.exe) from src\Avocado.cs, the same avocado as
# the About button. Run it again after changing the drawing, then build:
#   powershell -ExecutionPolicy Bypass -File installer\make-icon.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$avocado = Get-Content (Join-Path $root 'src\Avocado.cs') -Raw -Encoding UTF8
$maker = @'
namespace PptSelectionExport
{
    public static class IconMaker
    {
        /// <summary>An .ico with the sizes Windows asks for, each a PNG (as Windows Vista and later read them).</summary>
        public static void Write(string path)
        {
            int[] sizes = { 16, 20, 24, 32, 40, 48, 64, 256 };
            var images = new System.Collections.Generic.List<byte[]>();
            foreach (int s in sizes)
            {
                using (var bmp = new System.Drawing.Bitmap(s, s, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                {
                    using (var g = System.Drawing.Graphics.FromImage(bmp))
                    {
                        g.Clear(System.Drawing.Color.Transparent);
                        float m = s >= 48 ? s / 32f : 0.5f;
                        Avocado.Draw(g, new System.Drawing.RectangleF(m, m, s - 2 * m, s - 2 * m), false);
                    }
                    using (var ms = new System.IO.MemoryStream())
                    {
                        bmp.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
                        images.Add(ms.ToArray());
                    }
                }
            }
            using (var f = new System.IO.BinaryWriter(System.IO.File.Create(path)))
            {
                f.Write((short)0); f.Write((short)1); f.Write((short)sizes.Length);
                int offset = 6 + 16 * sizes.Length;
                for (int i = 0; i < sizes.Length; i++)
                {
                    byte side = (byte)(sizes[i] >= 256 ? 0 : sizes[i]);
                    f.Write(side); f.Write(side); f.Write((byte)0); f.Write((byte)0);
                    f.Write((short)1); f.Write((short)32);
                    f.Write(images[i].Length); f.Write(offset);
                    offset += images[i].Length;
                }
                foreach (byte[] image in images) f.Write(image);
            }
        }
    }
}
'@
Add-Type -TypeDefinition ($avocado + "`n" + $maker) -ReferencedAssemblies System.Drawing
$ico = Join-Path $root 'installer\setup.ico'
[PptSelectionExport.IconMaker]::Write($ico)
Write-Host "图标已生成 / Icon written: $ico"
