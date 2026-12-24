using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;

namespace PowerPanes.AddIn.Roadmap
{
    /// <summary>
    /// Turns a photograph into the blurred, slide-shaped backdrop the title slides use.
    ///
    /// ## WHY POWERPANES BLURS IT RATHER THAN POWERPOINT (owner's decision, 2026-12-01)
    ///
    /// The owner's deck blurs its backdrops with Format Picture &gt; Artistic Effects, which
    /// stores `&lt;a14:artisticBlur radius="21"/&gt;`. **There is no object-model API for
    /// artistic effects at all**, and the format painter does not carry one: measured
    /// 2026-12-01, `Shape.PickUp()` on a blurred picture followed by `Shape.Apply()` on a
    /// clean one returns successfully and transfers nothing -- the effect is simply absent
    /// from the saved XML. A generator that trusted that call would have inserted sharp
    /// pictures and reported that it had blurred them.
    ///
    /// So the choice was a blur baked into the bitmap or a manual step per deck, and the
    /// owner chose baked. The cost is that it cannot be dialled back in PowerPoint
    /// afterwards; the gain is that the deck carries one copy of each image instead of the
    /// two an artistic effect stores (the original and PowerPoint's cached blurred layer).
    ///
    /// ## Cropping belongs here too
    ///
    /// The backdrop is full-bleed, so a photograph that is not the slide's shape has to
    /// lose something. Doing it here means the picture that reaches PowerPoint is already
    /// exactly the right shape: nothing is stretched, and nothing hangs over the edge of
    /// the slide to be tidied up by hand later. The crop is centered, which is where the
    /// subject of a photograph usually is and is what every "fill" control does.
    /// </summary>
    internal static class Backdrop
    {
        /// <summary>
        /// Wide enough that the blur has something to work with and small enough that a
        /// deck of a dozen backdrops is not a hundred megabytes. A blurred image carries
        /// no fine detail by definition, so resolution past this buys file size and
        /// nothing else.
        /// </summary>
        private const int MaxWidth = 1600;

        /// <summary>
        /// Blur radius as a fraction of the image width.
        ///
        /// HALVED ON 2026-12-02 at the owner's request -- "the blur effect on the images is
        /// too strong, can you try cutting the effect in half". It was 1/76, chosen so that
        /// a 1600px backdrop got about the 21px radius his deck's artistic blur uses. That
        /// was the right target and the wrong result: three box passes approximate a
        /// Gaussian, and a Gaussian of a given radius spreads further than PowerPoint's
        /// artistic blur of the same number. Matching the NUMBER was never the point;
        /// matching how it looks behind white text is.
        ///
        /// Tying it to the width rather than fixing it in pixels is what makes a small
        /// source image and a large one come out looking the same -- the same mistake, in
        /// reverse, that the icon radius note in docs/powerpoint-findings.md records.
        /// </summary>
        private const double RadiusShare = 1.0 / 152.0;

        /// <summary>
        /// Box blur run three times. Three passes of a box approximate a Gaussian closely
        /// enough that nobody can tell on a photograph, and each pass is separable and
        /// linear in the radius, where a true Gaussian is not. This is an APPROXIMATION of
        /// PowerPoint's artistic blur, not a reproduction of it: the two will not be
        /// pixel-identical and are not meant to be.
        /// </summary>
        private const int Passes = 3;

        /// <summary>
        /// Reads <paramref name="sourcePath"/>, crops it centrally to
        /// <paramref name="aspect"/> (width / height), blurs it, and writes a PNG into the
        /// temp folder. Returns the path, which the caller deletes once PowerPoint has
        /// embedded it.
        /// </summary>
        internal static string Prepare(string sourcePath, double aspect)
        {
            using (var source = new Bitmap(sourcePath))
            using (Bitmap cropped = Crop(source, aspect))
            using (Bitmap scaled = Scale(cropped))
            {
                Blur(scaled, Math.Max(1, (int)Math.Round(scaled.Width * RadiusShare)));
                string path = Path.Combine(Path.GetTempPath(),
                    "powerpanes-backdrop-" + Guid.NewGuid().ToString("N") + ".png");
                scaled.Save(path, ImageFormat.Png);
                return path;
            }
        }

        private static Bitmap Crop(Bitmap source, double aspect)
        {
            if (aspect <= 0) aspect = 16.0 / 9.0;
            double have = (double)source.Width / source.Height;

            int w = source.Width, h = source.Height, x = 0, y = 0;
            if (have > aspect) { w = (int)Math.Round(h * aspect); x = (source.Width - w) / 2; }
            else if (have < aspect) { h = (int)Math.Round(w / aspect); y = (source.Height - h) / 2; }

            var cut = new Bitmap(Math.Max(1, w), Math.Max(1, h), PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(cut))
                g.DrawImage(source, new Rectangle(0, 0, cut.Width, cut.Height),
                            new Rectangle(x, y, cut.Width, cut.Height), GraphicsUnit.Pixel);
            return cut;
        }

        private static Bitmap Scale(Bitmap source)
        {
            if (source.Width <= MaxWidth)
                return source.Clone(new Rectangle(0, 0, source.Width, source.Height),
                                    PixelFormat.Format32bppArgb);

            int w = MaxWidth;
            int h = Math.Max(1, (int)Math.Round((double)source.Height * MaxWidth / source.Width));
            var small = new Bitmap(w, h, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(small))
            {
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.DrawImage(source, 0, 0, w, h);
            }
            return small;
        }

        /// <summary>
        /// Three separable box passes, in place.
        ///
        /// WORKING ON A COPIED BYTE ARRAY, NOT ON THE BITMAP. GetPixel/SetPixel on a
        /// 1600x900 image is nearly 1.5 million marshalled calls per pass and takes
        /// minutes; LockBits and a byte array take a few milliseconds. This is the one
        /// place in PowerPanes where that distinction matters, and it is the reason this
        /// is not six lines long.
        /// </summary>
        private static void Blur(Bitmap image, int radius)
        {
            int w = image.Width, h = image.Height;
            Rectangle all = new Rectangle(0, 0, w, h);
            BitmapData data = image.LockBits(all, ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            try
            {
                int stride = data.Stride;
                var pixels = new byte[stride * h];
                System.Runtime.InteropServices.Marshal.Copy(data.Scan0, pixels, 0, pixels.Length);
                var scratch = new byte[pixels.Length];

                for (int pass = 0; pass < Passes; pass++)
                {
                    BoxRows(pixels, scratch, w, h, stride, radius);
                    BoxColumns(scratch, pixels, w, h, stride, radius);
                }

                System.Runtime.InteropServices.Marshal.Copy(pixels, 0, data.Scan0, pixels.Length);
            }
            finally { image.UnlockBits(data); }
        }

        private static void BoxRows(byte[] from, byte[] to, int w, int h, int stride, int radius)
        {
            for (int y = 0; y < h; y++)
            {
                int row = y * stride;
                for (int channel = 0; channel < 4; channel++)
                {
                    int sum = 0, count = 0;
                    // Prime the window on the left edge, clamping rather than wrapping so
                    // the edge of the picture does not bleed in from the far side.
                    for (int x = -radius; x <= radius; x++)
                    {
                        sum += from[row + Clamp(x, w) * 4 + channel];
                        count++;
                    }
                    for (int x = 0; x < w; x++)
                    {
                        to[row + x * 4 + channel] = (byte)(sum / count);
                        sum -= from[row + Clamp(x - radius, w) * 4 + channel];
                        sum += from[row + Clamp(x + radius + 1, w) * 4 + channel];
                    }
                }
            }
        }

        private static void BoxColumns(byte[] from, byte[] to, int w, int h, int stride, int radius)
        {
            for (int x = 0; x < w; x++)
            {
                int column = x * 4;
                for (int channel = 0; channel < 4; channel++)
                {
                    int sum = 0, count = 0;
                    for (int y = -radius; y <= radius; y++)
                    {
                        sum += from[Clamp(y, h) * stride + column + channel];
                        count++;
                    }
                    for (int y = 0; y < h; y++)
                    {
                        to[y * stride + column + channel] = (byte)(sum / count);
                        sum -= from[Clamp(y - radius, h) * stride + column + channel];
                        sum += from[Clamp(y + radius + 1, h) * stride + column + channel];
                    }
                }
            }
        }

        private static int Clamp(int value, int limit)
        {
            if (value < 0) return 0;
            if (value >= limit) return limit - 1;
            return value;
        }
    }
}
