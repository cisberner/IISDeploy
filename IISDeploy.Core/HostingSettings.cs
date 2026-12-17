using Microsoft.Web.Administration;

namespace IISDeploy.Core;

/// <summary>
/// The IIS settings that keep a site's application warm and running: the application pool's
/// Start Mode, Idle Time-out and regular recycle interval, and the site's Preload Enabled. The
/// defaults start the worker process with IIS instead of with the first request, never shut it
/// down when idle, never recycle it on a timer, and warm the application up as soon as it
/// starts. Applied to a new site and on every update of an existing one.
/// </summary>
public sealed class HostingSettings
{
    /// <summary>The largest Idle Time-out IIS accepts: 30 days, in minutes.</summary>
    public const int MaxIdleTimeoutMinutes = 43200;

    /// <summary>
    /// IIS: App Pool > Advanced Settings > Start Mode. AlwaysRunning starts the worker process
    /// with IIS; OnDemand waits for the first request.
    /// </summary>
    public StartMode StartMode { get; init; } = StartMode.AlwaysRunning;

    /// <summary>
    /// IIS: App Pool > Advanced Settings > Idle Time-out (minutes). 0 never shuts an idle
    /// worker process down.
    /// </summary>
    public int IdleTimeoutMinutes { get; init; }

    /// <summary>The largest Regular Time Interval IIS accepts: 30 days, in minutes.</summary>
    public const int MaxRecycleIntervalMinutes = 43200;

    /// <summary>
    /// IIS: App Pool > Recycling > Regular Time Interval (minutes). 0 never recycles the worker
    /// process on a timer. IIS's own default of 1740 restarts it every 29 hours, so at an hour
    /// that moves through the day, and with it everything the application holds in memory
    /// (signed-in sessions, for one). Specific Times set in IIS Manager are left as they are: a
    /// recycle at a fixed hour of the night stays a choice made there.
    /// </summary>
    public int RecycleIntervalMinutes { get; init; }

    /// <summary>
    /// IIS: Site > Advanced Settings > Preload Enabled. Warms the application up as soon as
    /// the worker process starts; needs the IIS feature Application Initialization.
    /// </summary>
    public bool PreloadEnabled { get; init; } = true;

    /// <summary>
    /// Returns why these settings cannot be applied, or null when they can.
    /// </summary>
    public string? Validate()
    {
        if (StartMode != StartMode.AlwaysRunning && StartMode != StartMode.OnDemand)
            return $"Invalid start mode '{StartMode}'.";

        if (IdleTimeoutMinutes < 0 || IdleTimeoutMinutes > MaxIdleTimeoutMinutes)
            return $"Invalid idle time-out '{IdleTimeoutMinutes}'. Valid range is 0-{MaxIdleTimeoutMinutes} minutes.";

        if (RecycleIntervalMinutes < 0 || RecycleIntervalMinutes > MaxRecycleIntervalMinutes)
            return $"Invalid recycle interval '{RecycleIntervalMinutes}'. Valid range is 0-{MaxRecycleIntervalMinutes} minutes.";

        return null;
    }
}
