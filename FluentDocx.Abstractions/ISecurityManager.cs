namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for document security operations (signatures, encryption, permissions).
/// </summary>
public interface ISecurityManager
{
    /// <summary>Applies a digital signature to the document.</summary>
    void Sign(object document, string certificatePath, string password);

    /// <summary>Verifies a digital signature on the document.</summary>
    bool VerifySignature(object document);

    /// <summary>Applies encryption/permissions to the document.</summary>
    void Encrypt(object document, string password);

    /// <summary>Checks if the document is encrypted.</summary>
    bool IsEncrypted(object document);
}
