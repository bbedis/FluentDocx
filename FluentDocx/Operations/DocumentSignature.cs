using System.Security.Cryptography;
using System.Security.Cryptography.Pkcs;
using System.Security.Cryptography.X509Certificates;

namespace FluentDocx.Operations;

/// <summary>
/// Signs and verifies a <c>.docx</c> package with a CMS/PKCS#7 detached signature
/// (v7 Phase E — signatures).
/// </summary>
/// <remarks>
/// <para>
/// The signature covers the <em>package bytes</em>, not the in-memory model: sign the
/// bytes a <c>.docx</c> save produced, verify the same bytes later. This is why
/// E.0 (deterministic serialisation) landed first — two saves of the same logical
/// document are byte-identical, so a signature made over one save verifies against
/// any other, in this process or another.
/// </para>
/// <para>
/// The signature is <em>detached</em>: it lives beside the document, not inside it.
/// An embedded signature would have to cover the package that contains it, which is
/// a fixed point that only partial (per-part, XAdES-style) signatures solve —
/// recorded as out of scope by the v7 plan. What this class implements is CMS/PKCS#7
/// over the whole package, stated plainly rather than as generic "digital signatures".
/// </para>
/// <para>
/// Verification checks the signature against the signer certificate carried in the
/// message itself. Whether that certificate is <em>trusted</em> is the caller's
/// decision; this class reports only whether the content and the signature agree.
/// </para>
/// </remarks>
public static class DocumentSignature
{
    /// <summary>
    /// The OID for SHA-256 (<c>2.16.840.1.101.3.4.2.1</c>), set explicitly because a
    /// default-constructed signer's digest choice should not depend on platform defaults.
    /// </summary>
    private static readonly Oid Sha256Oid = new("2.16.840.1.101.3.4.2.1");

    /// <summary>
    /// Signs <paramref name="packageBytes"/> — a saved <c>.docx</c> package — and returns
    /// the detached CMS/PKCS#7 signature.
    /// </summary>
    /// <param name="packageBytes">The exact bytes to sign. Sign the save output, unmodified.</param>
    /// <param name="certificate">
    /// The signer's X.509 certificate, with its private key. The certificate (public part)
    /// travels inside the signature; verification uses it from there.
    /// </param>
    /// <exception cref="ArgumentNullException">Either argument is <see langword="null"/>.</exception>
    /// <exception cref="CryptographicException">The certificate has no private key, or signing fails.</exception>
    public static byte[] Sign(byte[] packageBytes, X509Certificate2 certificate)
    {
        ArgumentNullException.ThrowIfNull(packageBytes);
        ArgumentNullException.ThrowIfNull(certificate);

        var signer = new CmsSigner(certificate)
        {
            DigestAlgorithm = Sha256Oid,
            IncludeOption = X509IncludeOption.EndCertOnly,
        };

        var cms = new SignedCms(new ContentInfo(packageBytes), detached: true);
        cms.ComputeSignature(signer);
        return cms.Encode();
    }

    /// <summary>
    /// Verifies a detached CMS/PKCS#7 signature over <paramref name="packageBytes"/>.
    /// </summary>
    /// <param name="packageBytes">The bytes the signature was made over, unmodified.</param>
    /// <param name="signature">The signature bytes returned by <see cref="Sign"/>.</param>
    /// <returns>
    /// <see langword="true"/> when the signature is valid over the content;
    /// <see langword="false"/> when the content was altered or the signature is malformed.
    /// Trust of the signer certificate is <em>not</em> evaluated — only the signature itself.
    /// </returns>
    /// <exception cref="ArgumentNullException">Either argument is <see langword="null"/>.</exception>
    public static bool Verify(byte[] packageBytes, byte[] signature)
    {
        ArgumentNullException.ThrowIfNull(packageBytes);
        ArgumentNullException.ThrowIfNull(signature);

        try
        {
            var cms = new SignedCms(new ContentInfo(packageBytes), detached: true);
            cms.Decode(signature);
            cms.CheckSignature(verifySignatureOnly: true);
            return true;
        }
        catch (CryptographicException)
        {
            // A bad signature, tampered content, or malformed CMS — all one answer: not valid.
            return false;
        }
        catch (FormatException)
        {
            return false;
        }
    }

    /// <summary>
    /// Signs the file at <paramref name="docxPath"/> and returns the detached signature bytes.
    /// </summary>
    /// <exception cref="ArgumentNullException">Either argument is <see langword="null"/>.</exception>
    /// <exception cref="FileNotFoundException"><paramref name="docxPath"/> does not exist.</exception>
    /// <exception cref="CryptographicException">The certificate has no private key, or signing fails.</exception>
    public static byte[] SignFile(string docxPath, X509Certificate2 certificate)
    {
        ArgumentNullException.ThrowIfNull(docxPath);
        ArgumentNullException.ThrowIfNull(certificate);
        return Sign(File.ReadAllBytes(docxPath), certificate);
    }

    /// <summary>
    /// Verifies the detached signature at <paramref name="signaturePath"/> against the
    /// document at <paramref name="docxPath"/>.
    /// </summary>
    /// <returns>
    /// <see langword="true"/> when the signature is valid over the document;
    /// <see langword="false"/> when either file's content does not match the signature.
    /// </returns>
    /// <exception cref="ArgumentNullException">Either path is <see langword="null"/>.</exception>
    /// <exception cref="FileNotFoundException">Either path does not exist.</exception>
    public static bool VerifyFile(string docxPath, string signaturePath)
    {
        ArgumentNullException.ThrowIfNull(docxPath);
        ArgumentNullException.ThrowIfNull(signaturePath);
        return Verify(File.ReadAllBytes(docxPath), File.ReadAllBytes(signaturePath));
    }
}