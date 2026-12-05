using System.Collections.Concurrent;

namespace FluentDocx.Events;

/// <summary>
/// Central event aggregator (event bus) that routes events from publishers
/// to subscribers. Thread-safe, in-process pub/sub.
/// </summary>
public sealed class EventAggregator : IEventPublisher
{
    private readonly ConcurrentDictionary<Type, List<IEventSubscriber>> _subscribers = new();
    private readonly object _lock = new();

    /// <summary>
    /// Registers a subscriber for specific event types.
    /// </summary>
    public void Subscribe(IEventSubscriber subscriber)
    {
        if (subscriber == null)
            throw new ArgumentNullException(nameof(subscriber));

        lock (_lock)
        {
            foreach (var eventType in subscriber.EventTypes)
            {
                if (!_subscribers.TryGetValue(eventType, out var list))
                {
                    list = new List<IEventSubscriber>();
                    _subscribers[eventType] = list;
                }
                if (!list.Contains(subscriber))
                    list.Add(subscriber);
            }
        }
    }

    /// <summary>
    /// Registers a typed subscriber.
    /// </summary>
    public void Subscribe<T>(IEventSubscriber<T> subscriber) where T : DocumentEvent
    {
        Subscribe((IEventSubscriber)subscriber);
    }

    /// <summary>
    /// Unregisters a subscriber.
    /// </summary>
    public void Unsubscribe(IEventSubscriber subscriber)
    {
        if (subscriber == null)
            throw new ArgumentNullException(nameof(subscriber));

        lock (_lock)
        {
            foreach (var kvp in _subscribers)
            {
                kvp.Value.Remove(subscriber);
            }
        }
    }

    /// <inheritdoc />
    public void Publish(DocumentEvent @event)
    {
        if (@event == null)
            throw new ArgumentNullException(nameof(@event));

        var subscribers = GetSubscribersForEvent(@event);
        foreach (var subscriber in subscribers)
        {
            try
            {
                subscriber.Handle(@event);
            }
            catch
            {
                // A subscriber's failure should not break the event pipeline.
                // In production, this would route to a logging system.
            }
        }
    }

    /// <inheritdoc />
    public void Publish<T>() where T : DocumentEvent
    {
        var @event = (DocumentEvent)Activator.CreateInstance(typeof(T))!;
        Publish(@event);
    }

    private IReadOnlyList<IEventSubscriber> GetSubscribersForEvent(DocumentEvent @event)
    {
        lock (_lock)
        {
            if (_subscribers.TryGetValue(@event.GetType(), out var list) && list.Count > 0)
                return list.AsReadOnly();

            // Check base types
            foreach (var kvp in _subscribers)
            {
                if (kvp.Key.IsAssignableFrom(@event.GetType()) && kvp.Value.Count > 0)
                    return kvp.Value.AsReadOnly();
            }

            return Array.Empty<IEventSubscriber>();
        }
    }
}
