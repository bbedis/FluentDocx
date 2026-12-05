namespace FluentDocx.Internal;

/// <summary>
/// Math and unit conversion utilities for document layout.
/// Handles points, half-points, EMUs, and pixels conversions.
/// </summary>
internal static class MathHelper
{
    /// <summary>
    /// Points to half-points (used by Open XML w:sz).
    /// </summary>
    public static int PointsToHalfPoints(double points) => (int)Math.Round(points * 2);

    /// <summary>
    /// Half-points to points.
    /// </summary>
    public static double HalfPointsToPoints(int halfPoints) => halfPoints / 2.0;

    /// <summary>
    /// Points to EMUs (English Metric Units, used by Open XML).
    /// 1 point = 12700 EMUs.
    /// </summary>
    public static int PointsToEmus(double points) => (int)Math.Round(points * 12700);

    /// <summary>
    /// EMUs to points.
    /// </summary>
    public static double EmusToPoints(int emus) => emus / 12700.0;

    /// <summary>
    /// Points to pixels (96 DPI default).
    /// </summary>
    public static double PointsToPixels(double points) => points * 96.0 / 72.0;

    /// <summary>
    /// Pixels to points.
    /// </summary>
    public static double PixelsToPoints(double pixels) => pixels * 72.0 / 96.0;

    /// <summary>
    /// Points to millimeters.
    /// </summary>
    public static double PointsToMillimeters(double points) => points * 25.4 / 72.0;

    /// <summary>
    /// Millimeters to points.
    /// </summary>
    public static double MillimetersToPoints(double mm) => mm * 72.0 / 25.4;

    /// <summary>
    /// Clamps a value between min and max.
    /// </summary>
    public static double Clamp(double value, double min, double max) =>
        Math.Max(min, Math.Min(max, value));

    /// <summary>
    /// Clamps an integer value between min and max.
    /// </summary>
    public static int Clamp(int value, int min, int max) =>
        Math.Max(min, Math.Min(max, value));

    /// <summary>
    /// Calculates the average of two values.
    /// </summary>
    public static double Average(double a, double b) => (a + b) / 2.0;

    /// <summary>
    /// Linear interpolation between a and b by factor t.
    /// </summary>
    public static double Lerp(double a, double b, double t) => a + (b - a) * t;
}
