namespace FluentDocx.Model;

/// <summary>
/// An inline image element. Both file-path and raw-byte constructors are provided.
/// The in-memory model carries only bytes + format — no path dependency survives construction.
/// </summary>
public sealed class WordImage : WordElement
{
    /// <summary>Accepts a visitor for polymorphic dispatch.</summary>
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(WordDocument target) =>
        target.AddElement(new WordImage(Data, Format, WidthPt, HeightPt, RotationDeg));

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

    /// <summary>Creates an image from a file path. Reads the file bytes and infers format from extension.</summary>
    public WordImage(string path)
    {
        if (path is null) throw new ArgumentNullException(nameof(path));
        Data = File.ReadAllBytes(path);
        Format = Path.GetExtension(path).TrimStart('.').ToLowerInvariant() switch
        {
            "png"  => "png",
            "jpg" or "jpeg" => "jpeg",
            "gif"  => "gif",
            "bmp"  => "bmp",
            "webp" => "webp",
            _      => "png",
        };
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
