namespace FluentDocx.Events;

/// <summary>
/// Publishes events to subscribers. Follows the Mediator pattern
/// for cross-cutting concerns (logging, validation, metrics).
/// </summary>
public interface IEventPublisher
{
    /// <summary>
    /// Publishes an event to all registered subscribers.
    /// </summary>
    void Publish(DocumentEvent @event);

    /// <summary>
    /// Publishes an event only to subscribers of the specific type.
    /// </summary>
    void Publish<T>() where T : DocumentEvent;
}

/// <summary>
/// Subscribes to events by type.
/// </summary>
public interface IEventSubscriber
{
    /// <summary>
    /// Handles a published event.
    /// </summary>
    void Handle(DocumentEvent @event);

    /// <summary>
    /// The types of events this subscriber is interested in.
    /// </summary>
    System.Collections.Generic.IEnumerable<System.Type> EventTypes { get; }
}

/// <summary>
/// Generic subscriber for strongly-typed event handling.
/// </summary>
/// <typeparam name="T">The event type to handle.</typeparam>
public interface IEventSubscriber<T> : IEventSubscriber where T : DocumentEvent
{
    /// <summary>Handles a typed event.</summary>
    void Handle(T @event);

    /// <inheritdoc />
    void IEventSubscriber.Handle(DocumentEvent @event)
    {
        if (@event is T typed)
            Handle(typed);
    }

    /// <inheritdoc />
    System.Collections.Generic.IEnumerable<System.Type> IEventSubscriber.EventTypes => new[] { typeof(T) };
}
