using FluentAssertions.Extensibility;

// FluentAssertions 8+ prints a soft license warning on every test run unless the
// assembly acknowledges it here. This project is non-commercial/open-source use,
// which the Xceed Community License covers free of charge.
[assembly: AssertionEngineInitializer(
    typeof(AssertionEngineInitializer),
    nameof(AssertionEngineInitializer.AcknowledgeSoftWarning))]

public static class AssertionEngineInitializer
{
    public static void AcknowledgeSoftWarning()
    {
        License.Accepted = true;
    }
}