using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;

namespace RdpWrapKit.Coordinator
{
    internal sealed class Settings
    {
        internal int MaxCpu, MinMiB, MinPercent, SpacingSeconds;

        internal static Settings Parse(string json)
        {
            if (json.Length > 4096) throw new InvalidDataException("Configuration exceeds 4096 characters.");
            var values = new Dictionary<string, int>(StringComparer.Ordinal);
            // The configuration grammar is a flat JSON object containing named integer fields.
            // Framework's JSON reader accepts trailing input after the first complete object.
            const string ws = @"[ \r\n\t]*";
            const string field = "\"" + "(?<key>[A-Za-z]+)" + "\"" + ws + ":" + ws + "(?<value>0|[1-9][0-9]*)";
            var match = Regex.Match(json, @"\A" + ws + @"\{" + ws + field + "(?:" + ws + "," + ws + field +
                ")*" + ws + @"\}" + ws + @"\z", RegexOptions.CultureInvariant);
            if (!match.Success) throw new InvalidDataException("Expected a JSON object containing named integer settings.");
            var names = match.Groups["key"].Captures;
            var numbers = match.Groups["value"].Captures;
            for (int i = 0; i < names.Count; i++)
            {
                int value;
                if (!int.TryParse(numbers[i].Value, NumberStyles.None, CultureInfo.InvariantCulture, out value))
                    throw new InvalidDataException("Integer out of range for " + names[i].Value);
                values.Add(names[i].Value, value);
            }
            Func<string, int, int, int> required = (name, min, max) => {
                int value;
                if (!values.TryGetValue(name, out value) || value < min || value > max)
                    throw new InvalidDataException(name + " must be an integer from " + min + " to " + max + ".");
                return value;
            };
            var result = new Settings {
                MaxCpu = required("maxCpuPercent", 1, 100), MinMiB = required("minAvailableMiB", 1, int.MaxValue),
                MinPercent = required("minAvailablePercent", 1, 100), SpacingSeconds = required("startupSpacingSeconds", 0, 3600)
            };
            if (values.Count != 4) throw new InvalidDataException("Unknown coordinator configuration setting.");
            return result;
        }
    }

    internal static class Cpu
    {
        internal static double Busy(ulong oldIdle, ulong oldKernel, ulong oldUser, ulong idle, ulong kernel, ulong user)
        {
            if (idle < oldIdle || kernel < oldKernel || user < oldUser) return double.NaN;
            double elapsed = (double)(kernel - oldKernel) + (user - oldUser);
            double idleDelta = idle - oldIdle;
            return elapsed == 0 || idleDelta > elapsed ? double.NaN : 100 * ((elapsed - idleDelta) / elapsed);
        }
    }

    internal sealed class Ticket
    {
        internal string Sid;
        internal int Session;
        internal long Deadline;
        internal bool Matches(string sid, int session) { return Sid == sid && Session == session; }
    }

    internal sealed class Snapshot
    {
        internal double Cpu;
        internal long Available, Total, Age, Expiry;
        internal int Depth, Position;
        internal string Reason;
    }

    internal sealed class Admission
    {
        internal const int Lifetime = 5000, MaxWait = 1800000, Stale = 6000, Capacity = 32;
        readonly Settings settings;
        readonly Func<long> clock;
        readonly List<Ticket> queue = new List<Ticket>();
        Ticket granted;
        long expiry, holdUntil, lastSample = -1, available, total;
        double cpu = double.NaN;
        int healthy;
        bool stopped;
        string sampleReason = "Missing telemetry";

        internal Admission(Settings settings, Func<long> clock)
        {
            this.settings = settings;
            this.clock = clock;
            holdUntil = clock() + Lifetime + settings.SpacingSeconds * 1000L;
        }

        internal void Record(double busy, long availableBytes, long totalBytes, string failure = null)
        {
            lock (queue)
            {
                long now = clock();
                if (lastSample < 0 || now - lastSample > Stale) healthy = 0;
                lastSample = now;
                cpu = busy; available = availableBytes; total = totalBytes;
                sampleReason = failure;
                if (sampleReason == null)
                {
                    if (double.IsNaN(cpu) || cpu < 0 || cpu > 100 || available < 0 || total <= 0 || available > total)
                        sampleReason = "Invalid telemetry";
                    else if (cpu >= settings.MaxCpu) sampleReason = "CPU threshold";
                    else if (available < settings.MinMiB * 1048576L || (decimal)available * 100 < (decimal)total * settings.MinPercent)
                        sampleReason = "Available memory";
                }
                healthy = sampleReason == null ? Math.Min(3, healthy + 1) : 0;
            }
        }

        internal Ticket Enqueue(string sid, int session)
        {
            lock (queue)
            {
                long now = clock();
                if (stopped) throw new InvalidOperationException("Coordinator is stopping.");
                if (string.IsNullOrEmpty(sid) || sid == "S-1-5-7" || session <= 0)
                    throw new InvalidOperationException("Launch requires an authenticated interactive session.");
                queue.RemoveAll(t => t.Deadline <= now);
                if ((now < expiry && granted.Matches(sid, session)) || queue.Exists(t => t.Matches(sid, session)))
                    throw new InvalidOperationException("A launch for this account and session is already outstanding.");
                if (queue.Count >= Capacity) throw new InvalidOperationException("Launch queue is full.");
                var ticket = new Ticket { Sid = sid, Session = session, Deadline = now + MaxWait };
                queue.Add(ticket);
                return ticket;
            }
        }

        internal void Remove(Ticket ticket) { lock (queue) queue.Remove(ticket); }
        internal void Stop() { lock (queue) { stopped = true; queue.Clear(); } }

        Snapshot Read(long now)
        {
            queue.RemoveAll(t => t.Deadline <= now);
            long age = lastSample < 0 ? -1 : now - lastSample;
            string reason = age > Stale ? "Stale telemetry" : sampleReason;
            if (reason == null && healthy < 3) reason = "Collecting healthy samples";
            if (reason == null && now < holdUntil) reason = "Startup spacing";
            return new Snapshot { Cpu = cpu, Available = available, Total = total, Age = age,
                Depth = queue.Count, Reason = reason ?? "Ready" };
        }

        internal Snapshot Status() { lock (queue) return Read(clock()); }

        internal Snapshot Poll(Ticket ticket, bool mayGrant = true)
        {
            lock (queue)
            {
                long now = clock();
                var snapshot = Read(now);
                int index = queue.IndexOf(ticket);
                if (index < 0) throw new InvalidOperationException("Launch request expired or ended.");
                if (!mayGrant || index != 0 || snapshot.Reason != "Ready")
                {
                    snapshot.Position = index + 1;
                    if (index != 0 && snapshot.Reason == "Ready") snapshot.Reason = "Waiting for earlier request";
                    return snapshot;
                }
                queue.RemoveAt(0);
                granted = ticket;
                expiry = now + Lifetime;
                holdUntil = expiry + settings.SpacingSeconds * 1000L;
                snapshot.Expiry = expiry;
                snapshot.Depth = queue.Count;
                return snapshot;
            }
        }
    }
}
