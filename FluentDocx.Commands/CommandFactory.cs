namespace FluentDocx.Commands;

/// <summary>
/// Factory for creating command instances by type name.
/// Supports simple command registration and resolution.
/// </summary>
public static class CommandFactory
{
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, System.Type> _registry = new();

    /// <summary>
    /// Registers a command type under a name.
    /// </summary>
    public static void Register(string name, System.Type commandType)
    {
        if (string.IsNullOrEmpty(name))
            throw new ArgumentException("Name is required.", nameof(name));
        if (!typeof(ICommand).IsAssignableFrom(commandType) &&
            !commandType.GetInterfaces().Any(i => i.IsGenericType && i.GetGenericTypeDefinition() == typeof(ICommand<>)))
            throw new ArgumentException($"Type '{commandType.Name}' does not implement ICommand or ICommand<T>.", nameof(commandType));

        _registry[name] = commandType;
    }

    /// <summary>
    /// Creates a command instance by registered name.
    /// </summary>
    public static object Create(string name)
    {
        if (!_registry.TryGetValue(name, out var type))
            throw new KeyNotFoundException($"Command '{name}' is not registered. Use CommandFactory.Register() first.");

        return Activator.CreateInstance(type) ?? throw new InvalidOperationException($"Failed to create command '{name}'.");
    }

    /// <summary>
    /// Checks if a command is registered.
    /// </summary>
    public static bool IsRegistered(string name) => _registry.ContainsKey(name);

    /// <summary>
    /// Pre-registers all built-in commands.
    /// </summary>
    public static void RegisterDefaults()
    {
        Register("merge", typeof(MergeDocumentsCommand));
        Register("extract", typeof(ExtractContentCommand));
        Register("convert", typeof(ConvertDocumentCommand));
    }
}
