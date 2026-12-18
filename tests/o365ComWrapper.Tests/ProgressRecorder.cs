using O365ComWrapper.Conversion;

internal sealed class ProgressRecorder : IProgress<ConversionProgress>
{
    public readonly List<ConversionProgress> Events = [];
    public void Report(ConversionProgress value) => Events.Add(value);
}
