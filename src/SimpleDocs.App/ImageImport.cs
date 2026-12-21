using SimpleDocs.Core;
using SimpleOffice.Localization;
using Windows.Graphics.Imaging;
using Windows.Storage.Streams;

namespace SimpleDocs.App;

/// <summary>
/// Prepara imágenes para el editor con los decodificadores de Windows: el editor solo muestra bien PNG, JPEG,
/// BMP y metarchivos, no aplica la orientación EXIF de las fotos y se vuelve lento con fotos de muchos megapíxeles.
/// </summary>
internal static class ImageImport
{
    public static readonly string[] Extensions = [".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"];

    /// <summary>Lado mayor máximo (px). Basta para imprimir a más de 300 ppp a lo ancho de la página.</summary>
    private const int MaxSidePx = 2400;

    public static bool IsImageFile(string path) =>
        Extensions.Contains(Path.GetExtension(path).ToLowerInvariant());

    /// <summary>Imagen de un archivo, a su tamaño natural (96 ppp) y como mucho al ancho útil de la página.</summary>
    public static async Task<InlineImage> FromFileAsync(string path)
    {
        var data = await File.ReadAllBytesAsync(path);
        try
        {
            var (bytes, widthPx, heightPx) = await NormalizeAsync(data);
            return InlineImage.FromBytes(bytes, widthPx * 0.75, heightPx * 0.75)
                   ?? throw new InvalidDataException();
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            throw new InvalidDataException(Loc.T("Docs.Image.Unsupported", Path.GetFileName(path)), ex);
        }
    }

    /// <summary>Pasa a PNG las imágenes de un documento abierto que el editor no puede mostrar (GIF, TIFF).</summary>
    /// <returns>false si alguna no se ha podido convertir (y se ha quitado).</returns>
    public static async Task<bool> PrepareAsync(TextDocument doc)
    {
        bool ok = true;
        foreach (var p in doc.Paragraphs)
            for (int i = 0; i < p.Runs.Count; i++)
            {
                if (p.Runs[i].Image is not { } image || RtfPictures.Build(image) is not null) continue;
                try
                {
                    var (bytes, _, _) = await NormalizeAsync(image.Data, forcePng: true);
                    p.Runs[i] = p.Runs[i] with { Image = image with { Data = bytes, Format = ImageFormat.Png } };
                }
                catch (Exception)
                {
                    p.Runs.RemoveAt(i--);
                    ok = false;
                }
            }
        return ok;
    }

    /// <summary>
    /// Devuelve los bytes que irán al documento y el tamaño original orientado (px). Los PNG y JPEG
    /// correctos se conservan tal cual; el resto se vuelve a codificar (girado y reducido si hace falta).
    /// </summary>
    private static async Task<(byte[] data, uint widthPx, uint heightPx)> NormalizeAsync(byte[] data, bool forcePng = false)
    {
        using var input = new InMemoryRandomAccessStream();
        await input.WriteAsync(System.Runtime.InteropServices.WindowsRuntime.WindowsRuntimeBufferExtensions.AsBuffer(data));
        input.Seek(0);
        var decoder = await BitmapDecoder.CreateAsync(input);
        uint w = decoder.OrientedPixelWidth, h = decoder.OrientedPixelHeight;

        var codec = decoder.DecoderInformation.CodecId;
        bool isJpeg = codec == BitmapDecoder.JpegDecoderId;
        bool keep = !forcePng && (isJpeg || codec == BitmapDecoder.PngDecoderId)
                    && Math.Max(w, h) <= MaxSidePx && await IsUprightAsync(decoder);
        if (keep) return (data, w, h);

        double scale = Math.Min(1, (double)MaxSidePx / Math.Max(w, h));
        // La escala se aplica antes de girar: va en las dimensiones sin orientar.
        var transform = new BitmapTransform
        {
            ScaledWidth = Math.Max(1, (uint)Math.Round(decoder.PixelWidth * scale)),
            ScaledHeight = Math.Max(1, (uint)Math.Round(decoder.PixelHeight * scale)),
            InterpolationMode = BitmapInterpolationMode.Fant,
        };
        bool swapped = decoder.OrientedPixelWidth != decoder.PixelWidth;
        uint outW = swapped ? transform.ScaledHeight : transform.ScaledWidth;
        uint outH = swapped ? transform.ScaledWidth : transform.ScaledHeight;

        var pixels = await decoder.GetPixelDataAsync(BitmapPixelFormat.Bgra8, BitmapAlphaMode.Straight, transform,
            ExifOrientationMode.RespectExifOrientation, ColorManagementMode.ColorManageToSRgb);

        bool asJpeg = isJpeg && !forcePng;
        using var output = new InMemoryRandomAccessStream();
        BitmapEncoder encoder;
        if (asJpeg)
        {
            var options = new BitmapPropertySet { ["ImageQuality"] = new BitmapTypedValue(0.9f, Windows.Foundation.PropertyType.Single) };
            encoder = await BitmapEncoder.CreateAsync(BitmapEncoder.JpegEncoderId, output, options);
        }
        else encoder = await BitmapEncoder.CreateAsync(BitmapEncoder.PngEncoderId, output);
        encoder.SetPixelData(BitmapPixelFormat.Bgra8, asJpeg ? BitmapAlphaMode.Ignore : BitmapAlphaMode.Straight,
            outW, outH, 96, 96, pixels.DetachPixelData());
        await encoder.FlushAsync();

        var result = new byte[output.Size];
        output.Seek(0);
        using (var reader = new DataReader(output))
        {
            await reader.LoadAsync((uint)output.Size);
            reader.ReadBytes(result);
        }
        return (result, w, h);
    }

    /// <summary>¿La foto se ve bien sin girarla? (sin etiqueta EXIF de orientación o con valor 1)</summary>
    private static async Task<bool> IsUprightAsync(BitmapDecoder decoder)
    {
        try
        {
            var props = await decoder.BitmapProperties.GetPropertiesAsync(new[] { "System.Photo.Orientation" });
            return !props.TryGetValue("System.Photo.Orientation", out var v) || Convert.ToInt32(v.Value) == 1;
        }
        catch (Exception)
        {
            return true;   // formatos sin metadatos
        }
    }
}
