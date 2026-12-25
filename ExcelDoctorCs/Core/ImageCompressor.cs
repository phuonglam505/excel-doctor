using System;
using System.IO;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace ExcelDoctor.Core;

public static class ImageCompressor
{
    /// <summary>Đọc siêu nhanh kích thước ảnh từ header mà KHÔNG giải mã pixel (tăng tốc 20x khi phân tích).</summary>
    public static bool TryInspectImageFast(byte[] data, out int width, out int height, out bool mayHaveAlpha)
    {
        width = 0;
        height = 0;
        mayHaveAlpha = false;
        try
        {
            using var ms = new MemoryStream(data, writable: false);
            var decoder = BitmapDecoder.Create(ms, BitmapCreateOptions.DelayCreation, BitmapCacheOption.None);
            if (decoder.Frames.Count == 0) return false;
            var frame = decoder.Frames[0];
            width = frame.PixelWidth;
            height = frame.PixelHeight;
            var fmt = frame.Format;
            mayHaveAlpha = fmt == PixelFormats.Bgra32 || fmt == PixelFormats.Pbgra32 ||
                           fmt == PixelFormats.Rgba64 || fmt == PixelFormats.Prgba64 ||
                           fmt == PixelFormats.Indexed8 || fmt == PixelFormats.Indexed4;
            return width > 0 && height > 0;
        }
        catch
        {
            return false;
        }
    }

    public static bool TryCompress(
        byte[] origBytes,
        string extLow,
        int maxDimension,
        int jpegQuality,
        bool convertOpaquePngToJpeg,
        out byte[] compressedBytes,
        out string newExt)
    {
        compressedBytes = origBytes;
        newExt = extLow;

        if (origBytes.Length < 4096) return false;

        try
        {
            using var ms = new MemoryStream(origBytes, writable: false);
            var decoder = BitmapDecoder.Create(ms, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad);
            if (decoder.Frames.Count == 0) return false;

            if (extLow == ".gif" && decoder.Frames.Count > 1) return false;

            BitmapSource src = decoder.Frames[0];
            int w = src.PixelWidth;
            int h = src.PixelHeight;
            if (w <= 0 || h <= 0) return false;

            if (maxDimension > 0 && Math.Max(w, h) > maxDimension)
            {
                double scale = maxDimension / (double)Math.Max(w, h);
                var scaled = new TransformedBitmap(src, new ScaleTransform(scale, scale));
                scaled.Freeze();
                src = scaled;
            }

            bool hasAlpha = HasRealTransparency(src);
            bool convertToJpg = !hasAlpha && (
                extLow is ".jpg" or ".jpeg" ||
                (convertOpaquePngToJpeg && extLow is ".png" or ".bmp" or ".tif" or ".tiff" or ".webp"));

            using var outMs = new MemoryStream();
            if (convertToJpg)
            {
                BitmapSource rgbSrc = src;
                if (src.Format != PixelFormats.Bgr24 && src.Format != PixelFormats.Bgr32 && src.Format != PixelFormats.Rgb24)
                {
                    var conv = new FormatConvertedBitmap(src, PixelFormats.Bgr24, null, 0);
                    conv.Freeze();
                    rgbSrc = conv;
                }
                var encoder = new JpegBitmapEncoder
                {
                    QualityLevel = Math.Clamp(jpegQuality, 30, 95)
                };
                encoder.Frames.Add(BitmapFrame.Create(rgbSrc));
                encoder.Save(outMs);
                newExt = extLow == ".jpeg" ? ".jpeg" : ".jpg";
            }
            else
            {
                var encoder = new PngBitmapEncoder
                {
                    Interlace = PngInterlaceOption.Off
                };
                encoder.Frames.Add(BitmapFrame.Create(src));
                encoder.Save(outMs);
                newExt = ".png";
            }

            byte[] result = outMs.ToArray();
            if (result.Length >= origBytes.Length)
                return false;

            compressedBytes = result;
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static bool HasRealTransparency(BitmapSource source)
    {
        var fmt = source.Format;
        if (fmt == PixelFormats.Bgr24 || fmt == PixelFormats.Rgb24 || fmt == PixelFormats.Bgr32 ||
            fmt == PixelFormats.Gray8 || fmt == PixelFormats.Gray16 || fmt == PixelFormats.BlackWhite ||
            fmt == PixelFormats.Bgr555 || fmt == PixelFormats.Bgr565 || fmt == PixelFormats.Cmyk32)
        {
            return false;
        }

        BitmapSource bgra = fmt == PixelFormats.Bgra32
            ? source
            : new FormatConvertedBitmap(source, PixelFormats.Bgra32, null, 0);

        int w = bgra.PixelWidth;
        int h = bgra.PixelHeight;
        int stride = w * 4;
        byte[] pixels = new byte[stride * h];
        bgra.CopyPixels(pixels, stride, 0);

        for (int i = 3; i < pixels.Length; i += 4)
        {
            if (pixels[i] < 255)
                return true;
        }
        return false;
    }
}
