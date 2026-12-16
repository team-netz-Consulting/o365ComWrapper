using System.Reflection;

namespace O365ComWrapper;

public static class ProductInfo
{
    public static string Version { get; } = typeof(ProductInfo).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion
        ?? typeof(ProductInfo).Assembly.GetName().Version?.ToString() ?? "unknown";
}
