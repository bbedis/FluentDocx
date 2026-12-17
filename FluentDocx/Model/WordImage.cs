namespace FluentDocx.Model;

/// <summary>
/// An inline image element. Both file-path and raw-byte constructors are provided.
/// The in-memory model carries only bytes + format — no path dependency survives construction.
/// </summary>
public sealed class WordImage : WordElement
{
    /// <summary>Accepts a visitor for polymorphic dispatch.</summary>
    internal override void Accept(IElementVisitor visitor, IRenderTarget? target) => visitor.Visit(this, target);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target) =>
        target.Add(new WordImage(Data, Format, WidthPt, HeightPt, RotationDeg));

    /// <summary>Raw image bytes.</summary>
    public byte[] Data { get; }

    /// <summary>MIME hint (e.g. "png", "jpeg"). Used to choose the OpenXML part type.</summary>
    public string Format { get; }

    /// <summary>Width in points, or null for auto (intrinsic).</summary>
    public double? WidthPt { get; }

    /// <summary>Height in points, or null for auto.</summary>
    public double? HeightPt { get; }

    /// <summary>Rotation in degrees clockwise (0–360). Default: 0.</summary>
    public double RotationDeg { get; set; }

    /// <summary>Sets rotation angle and returns self for chaining. Example: `doc.AddImage(data).Rotation(90)`</summary>
    public WordImage Rotation(double degrees)
    {
        RotationDeg = degrees;
        return this;
    }

    #region Constructors

    /// <summary>
    /// Creates an image from a file path. Reads the file bytes and reads the format
    /// off their signature — not off the extension, which can lie.
    /// </summary>
    public WordImage(string path)
    {
        if (path is null) throw new ArgumentNullException(nameof(path));
        Data = File.ReadAllBytes(path);
        Format = InferFormat(Data);
    }

    /// <summary>
    /// Reads the image format from the bytes' signature: PNG, JPEG, GIF, BMP or WebP.
    /// Bytes that match none throw — a guessed format writes a part type the image
    /// is not, and the document opens with a broken picture.
    /// </summary>
    /// <exception cref="ArgumentException">The bytes carry no recognised signature.</exception>
    internal static string InferFormat(byte[] data)
    {
        if (data.Length >= 4 && data[0] == 0x89 && data[1] == 0x50 && data[2] == 0x4E && data[3] == 0x47)
            return "png";
        if (data.Length >= 3 && data[0] == 0xFF && data[1] == 0xD8 && data[2] == 0xFF)
            return "jpeg";
        if (data.Length >= 4 && data[0] == 0x47 && data[1] == 0x49 && data[2] == 0x46 && data[3] == 0x38)
            return "gif"; // GIF87a / GIF89a
        if (data.Length >= 2 && data[0] == 0x42 && data[1] == 0x4D)
            return "bmp";
        if (data.Length >= 12 && data[0] == 0x52 && data[1] == 0x49 && data[2] == 0x46 && data[3] == 0x46
            && data[8] == 0x57 && data[9] == 0x45 && data[10] == 0x42 && data[11] == 0x50)
            return "webp"; // RIFF….WEBP
        throw new ArgumentException(
            "The image bytes carry no recognised signature (png, jpeg, gif, bmp, webp).",
            nameof(data));
    }

    /// <summary>Creates an image from a file path with uniform width/height in points.</summary>
    public WordImage(string path, double sizePt) : this(path)
    {
        WidthPt = HeightPt = sizePt;
    }

    /// <summary>Creates an image from raw bytes without dimensions. Returns self for chaining.</summary>
    public WordImage(byte[] data, string format)
    {
        if (data == null) throw new ArgumentNullException(nameof(data));
        if (data.Length == 0) throw new ArgumentException("Image data cannot be empty.", nameof(data));
        Data = data;
        Format = format ?? throw new ArgumentException("Format must be provided.", nameof(format));
    }

    /// <summary>Creates an image from raw bytes with optional dimensions.</summary>
    public WordImage(byte[] data, string format, double? widthPt, double? heightPt)
    {
        if (data == null) throw new ArgumentNullException(nameof(data));
        if (data.Length == 0) throw new ArgumentException("Image data cannot be empty.", nameof(data));
        Data = data;
        Format = format ?? throw new ArgumentException("Format must be provided.", nameof(format));
        WidthPt = widthPt;
        HeightPt = heightPt;
    }

    internal WordImage(byte[] data, string format, double? widthPt, double? heightPt, double rotationDeg)
        : this(data, format, widthPt, heightPt) => RotationDeg = rotationDeg;

    #endregion
}
