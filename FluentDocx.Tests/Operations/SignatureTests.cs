using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using FluentDocx.Model;
using FluentDocx.Operations;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Operations;

/// <summary>
/// v7 Phase E — CMS/PKCS#7 signatures over the document package. The plan's
/// acceptance criteria: a signed document verifies, a tampered document fails
/// verification, and unit tests cover both paths.
/// </summary>
/// <remarks>
/// <para>
/// The cross-save test is the one that ties Phase E to E.0: a signature made over
/// one save must verify against a <em>different</em> save of the same logical
/// document. That only holds because deterministic serialisation makes every save
/// byte-identical — without E.0 the signature would not survive re-serialisation.
/// </para>
/// </remarks>
public class SignatureTests
{
    /// <summary>A self-signed test certificate with a private key, generated in memory.</summary>
    private static X509Certificate2 CreateTestCertificate()
    {
        using var rsa = RSA.Create(2048);
        var request = new CertificateRequest(
            "CN=FluentDocx Signature Tests", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        return request.CreateSelfSigned(
            DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(365));
    }

    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    /// <summary>A document that touches every part the serializer can create.</summary>
    private static WordDocument Rich()
    {
        var doc = WordDocument.Create();
        doc.Header(h => h.Text("top"));
        doc.Footer(f => f.Text("bottom"));
        doc.Properties(p => { p.Title = "T"; p.Author = "A"; });
        doc.AddHeading("Head", 1);
        doc.AddParagraph("body");
        doc.AddTable(t => t.AddRow("a", "b"));
        return doc;
    }

    [Fact]
    public void SignThenVerify_SignedDocument_Verifies()
    {
        using var cert = CreateTestCertificate();
        var bytes = Render(Rich());

        var signature = DocumentSignature.Sign(bytes, cert);

        Assert.True(DocumentSignature.Verify(bytes, signature));
    }

    [Fact]
    public void Verify_TamperedContent_Fails()
    {
        using var cert = CreateTestCertificate();
        var bytes = Render(Rich());
        var signature = DocumentSignature.Sign(bytes, cert);

        // Flip one bit in the middle of the package — content, compression or
        // signature data, whichever it lands in: verification must fail.
        var tampered = (byte[])bytes.Clone();
        tampered[tampered.Length / 2] ^= 0x01;

        Assert.False(DocumentSignature.Verify(tampered, signature));
    }

    [Fact]
    public void Verify_MalformedSignature_FailsWithoutThrowing()
    {
        var bytes = Render(Rich());
        var garbage = RandomNumberGenerator.GetBytes(256);

        Assert.False(DocumentSignature.Verify(bytes, garbage));
    }

    [Fact]
    public void Signature_MadeOverOneSave_Verifies_AgainstAnotherSave()
    {
        // The E.0 payoff: two saves of the same logical document are
        // byte-identical, so a signature is not pinned to one save event.
        using var cert = CreateTestCertificate();
        var signature = DocumentSignature.Sign(Render(Rich()), cert);

        Assert.True(DocumentSignature.Verify(Render(Rich()), signature));
    }

    [Fact]
    public void Signature_IsDeterministic_TwoSignsOfSameContent_Match()
    {
        // PKCS#1 v1.5 signing is deterministic and the signer adds no time
        // attribute, so the same content signs to the same bytes. This is a
        // property, not a requirement — pinned so a future change (e.g. adding
        // a timestamp attribute) is a deliberate, visible one.
        using var cert = CreateTestCertificate();
        var bytes = Render(Rich());

        Assert.Equal(DocumentSignature.Sign(bytes, cert), DocumentSignature.Sign(bytes, cert));
    }

    [Fact]
    public void SignedDocument_StillLoadsThroughLoad()
    {
        // Signing must not cost content: the signed package opens like any other.
        using var cert = CreateTestCertificate();
        var bytes = Render(Rich());
        var signature = DocumentSignature.Sign(bytes, cert);

        Assert.True(DocumentSignature.Verify(bytes, signature));

        using var source = new MemoryStream(bytes);
        var loaded = WordDocument.Load(source);
        Assert.NotEmpty(loaded.Elements);
        Assert.Contains(loaded.Elements.OfType<WordParagraph>(), p => p.Text.Contains("body"));
    }

    [Fact]
    public void SignFile_ThenVerifyFile_RoundTrips()
    {
        using var cert = CreateTestCertificate();
        var docxPath = Path.Combine(Path.GetTempPath(), $"fdx-sign-{Guid.NewGuid():N}.docx");
        var sigPath = Path.Combine(Path.GetTempPath(), $"fdx-sign-{Guid.NewGuid():N}.cms");
        try
        {
            WordDocument.Create(docxPath).AddParagraph("signed file").Save();

            var signature = DocumentSignature.SignFile(docxPath, cert);
            File.WriteAllBytes(sigPath, signature);

            Assert.True(DocumentSignature.VerifyFile(docxPath, sigPath));

            // Tamper with the file on disk; verification must fail.
            var bytes = File.ReadAllBytes(docxPath);
            bytes[bytes.Length / 2] ^= 0x01;
            File.WriteAllBytes(docxPath, bytes);
            Assert.False(DocumentSignature.VerifyFile(docxPath, sigPath));
        }
        finally
        {
            File.Delete(docxPath);
            File.Delete(sigPath);
        }
    }

    [Fact]
    public void Sign_NullArguments_Throw()
    {
        using var cert = CreateTestCertificate();
        var bytes = Render(Rich());

        Assert.Throws<ArgumentNullException>(() => DocumentSignature.Sign(null!, cert));
        Assert.Throws<ArgumentNullException>(() => DocumentSignature.Sign(bytes, null!));
        Assert.Throws<ArgumentNullException>(() => DocumentSignature.Verify(null!, new byte[] { 1 }));
        Assert.Throws<ArgumentNullException>(() => DocumentSignature.Verify(bytes, null!));
        Assert.Throws<ArgumentNullException>(() => DocumentSignature.SignFile(null!, cert));
        Assert.Throws<ArgumentNullException>(() => DocumentSignature.VerifyFile(null!, "x"));
    }
}