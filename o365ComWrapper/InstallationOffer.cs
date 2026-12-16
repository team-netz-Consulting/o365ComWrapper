namespace O365ComWrapper;

public static class InstallationOffer
{
    public static int Run(bool alreadyRegistered, bool interactive, TextReader input, TextWriter output, Func<int> register)
    {
        if (alreadyRegistered || !interactive) return 0;
        output.Write("Eigene Diagnose-CLSID installieren (keine Excel-Übernahme)? [j/N] ");
        return input.ReadLine()?.Trim().Equals("j", StringComparison.OrdinalIgnoreCase) == true ? register() : 0;
    }
}
