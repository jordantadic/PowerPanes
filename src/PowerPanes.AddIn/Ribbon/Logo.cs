using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;

namespace PowerPanes.AddIn.Ribbon
{
    /// <summary>
    /// The logo at the left end of the PowerPanes tab, and where pressing it goes.
    ///
    /// The ribbon takes a System.Drawing.Bitmap from getImage as it is, transparency
    /// included, so nothing here converts it to an IPictureDisp. Microsoft's RibbonX image
    /// FAQ lists both, and the conversion is where transparency usually gets lost.
    /// </summary>
    internal static class Logo
    {
        /// <summary>
        /// THE ONE LINE TO CHANGE when the site exists. Must start with https://. While it is
        /// empty, pressing the logo shows the version instead.
        /// </summary>
        internal const string Website = "";

        private const string LightResource = "PowerPanes.AddIn.Ribbon.logo.png";
        private const string DarkResource = "PowerPanes.AddIn.Ribbon.logo-dark.png";

        /// <summary>A large ribbon button's picture at 100% display scaling.</summary>
        private const int LargeButton = 32;

        /// <summary>
        /// Drawn at the size the display wants, because Office stretches a picture that is
        /// the wrong size and a stretched logo is a blurred one.
        /// </summary>
        internal static Bitmap Draw(bool dark)
        {
            float dpi;
            using (Graphics screen = Graphics.FromHwnd(IntPtr.Zero)) dpi = screen.DpiX;
            return Draw(dark, Math.Max(LargeButton, (int)Math.Round(LargeButton * dpi / 96f)));
        }

        internal static Bitmap Draw(bool dark, int side)
        {
            string name = dark ? DarkResource : LightResource;
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
            {
                if (stream == null) throw new FileNotFoundException("no embedded picture " + name);
                using (var source = new Bitmap(stream))
                using (var edges = new ImageAttributes())
                {
                    var logo = new Bitmap(side, side, PixelFormat.Format32bppArgb);
                    using (Graphics g = Graphics.FromImage(logo))
                    {
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        // Without this the border pixels are blended with nothing and fade.
                        edges.SetWrapMode(WrapMode.TileFlipXY);
                        g.DrawImage(source, new Rectangle(0, 0, side, side),
                                    0, 0, source.Width, source.Height, GraphicsUnit.Pixel, edges);
                    }
                    return logo;
                }
            }
        }

        internal static string Version()
        {
            Version version = Assembly.GetExecutingAssembly().GetName().Version;
            return version == null ? "unknown" : version.ToString(3);
        }

        internal static string Tip()
        {
            return "Version " + Version() + "."
                   + (Website.Length > 0 ? " Press to open the PowerPanes website." : "");
        }
    }
}
