using System;
using System.Diagnostics;
using System.IO;
using System.Threading;

// Watcher threads only record a timestamp. The strip coalesces bursts on its UI
// thread and polls periodically in case OneDrive or Windows drops notifications.
internal sealed class SettingsWatch : IDisposable
{
    readonly Stopwatch clock = Stopwatch.StartNew();
    FileSystemWatcher profile, mirror;
    long changed = -1, nextCheck;
    int broken;

    internal bool Due()
    {
        long pending = Interlocked.Read(ref changed), now = clock.ElapsedMilliseconds;
        if (now < nextCheck && (pending < 0 || now - pending < 600)) return false;
        Interlocked.CompareExchange(ref changed, -1, pending);
        nextCheck = now + 15000;
        return true;
    }

    void Signal(object sender, FileSystemEventArgs e)
    {
        Interlocked.Exchange(ref changed, clock.ElapsedMilliseconds);
    }

    FileSystemWatcher Listen(string folder, string filter)
    {
        FileSystemWatcher watcher = null;
        try
        {
            watcher = new FileSystemWatcher(folder,filter);
            watcher.NotifyFilter = NotifyFilters.FileName | NotifyFilters.LastWrite | NotifyFilters.Size;
            watcher.Created += Signal;
            watcher.Changed += Signal;
            watcher.Renamed += Signal;
            watcher.Deleted += Signal;
            watcher.Error += delegate { Interlocked.Exchange(ref broken,1); };
            watcher.EnableRaisingEvents = true;
            return watcher;
        }
        catch (Exception)
        {
            if (watcher != null) watcher.Dispose();
            return null; // Checked again on the next poll.
        }
    }

    internal void Observe(string local, string cloud)
    {
        if (Interlocked.Exchange(ref broken,0)!=0 || mirror!=null && mirror.Path!=cloud) Dispose();
        if (profile==null) profile=Listen(local,"working-set.xml");
        if (mirror==null && Directory.Exists(cloud)) mirror=Listen(cloud,"*");
    }

    public void Dispose()
    {
        if (profile!=null) profile.Dispose();
        if (mirror!=null) mirror.Dispose();
        profile=mirror=null;
    }
}
