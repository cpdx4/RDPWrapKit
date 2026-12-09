using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using RdpWrapKit.Coordinator;

internal static class CoreTests
{
    const long MiB = 1048576;
    static long now;
    static int count;
    static Admission policy;
    static Settings settings;
    static string config;
    static void Check(bool value) { if (!value) throw new Exception("Assertion failed"); }
    static void Throws(Action action)
    {
        try { action(); }
        catch (Exception) { return; }
        throw new Exception("Expected rejection");
    }
    static void Case(string name, Action test)
    {
        now = 0;
        settings = Settings.Parse(config);
        policy = new Admission(settings, () => now);
        test();
        Console.WriteLine("PASS " + name);
        count++;
    }
    static void Sample(long time, double cpu = 40, long free = 3000, long total = 10000)
    {
        now = time;
        policy.Record(cpu, free * MiB, total * MiB);
    }
    static void Ready()
    {
        Sample(31000); Sample(33000); Sample(35000);
    }
    static void Reason(string reason) { Check(policy.Status().Reason == reason); }

    public static int Main(string[] args)
    {
        config = File.ReadAllText(args[0]);
        Case("default configuration", () => Check(settings.MaxCpu == 80 && settings.MinMiB == 2048 &&
            settings.MinPercent == 15 && settings.SpacingSeconds == 30));
        Case("invalid configuration", () => {
            foreach (var json in new[] { "{}", config.Replace("80", "101"), config.Replace("2048","0"),
                config.Replace("15","-1"), config.Replace("30","3601"), config.Replace("80","79.9"),
                config.Replace("\"maxCpuPercent\"", "\"unexpected\""),
                config.Replace("{", "{\"maxCpuPercent\":91,"), config.Replace("{","{\"permitSeconds\":900,"),
                config.Trim() + " {}" })
                try { Throws(() => Settings.Parse(json)); } catch (Exception e) { throw new Exception("Accepted " + json, e); }
        });
        Case("kernel includes idle", () => Check(Cpu.Busy(20, 50, 10, 50, 90, 30) == 50));
        Case("invalid cpu deltas", () => {
            Check(double.IsNaN(Cpu.Busy(20,50,10,19,90,30)));
            Check(double.IsNaN(Cpu.Busy(20,50,10,21,49,30)));
            Check(double.IsNaN(Cpu.Busy(20,50,10,21,90,9)));
            Check(double.IsNaN(Cpu.Busy(20,50,10,20,50,10)));
            Check(double.IsNaN(Cpu.Busy(20,50,10,100,90,30)));
        });
        Case("fresh healthy samples and startup reservation", () => {
            Reason("Missing telemetry"); Sample(28500); Sample(30500); Reason("Collecting healthy samples");
            Sample(32500); Reason("Startup spacing"); now = 34999; Reason("Startup spacing");
            now = 35000; Reason("Ready");
        });
        Case("strict CPU threshold", () => {
            Ready(); Sample(37000,80); Reason("CPU threshold"); Sample(39000,79.999); Reason("Collecting healthy samples");
        });
        Case("inclusive absolute and fractional memory thresholds", () => {
            Sample(35000, 0, 2047, 4096); Reason("Available memory");
            Sample(37000, 0, 2099, 14000); Reason("Available memory");
            Sample(39000, 0, 2100, 14000); Sample(41000,0,2048,4096); Sample(43000); Reason("Ready");
        });
        Case("invalid telemetry resets streak", () => {
            Ready(); Sample(37000, double.NaN); Reason("Invalid telemetry");
            Sample(39000, -1); Reason("Invalid telemetry"); Sample(41000, 101); Reason("Invalid telemetry");
            Sample(43000, 0, 0, 0); Reason("Invalid telemetry"); Sample(45000, 0, 200, 100); Reason("Invalid telemetry");
            Sample(47000); Reason("Collecting healthy samples");
        });
        Case("six second gap and stale age", () => {
            Ready(); now = 41000; Reason("Ready"); now++; Reason("Stale telemetry");
            Sample(now); Reason("Collecting healthy samples"); Sample(now + 2000); Sample(now + 6000); Reason("Ready");
        });
        Case("fifo, cancellation and lost grant reserve through spacing", () => {
            Ready(); var a = policy.Enqueue("A",1); var b = policy.Enqueue("B",1); var c = policy.Enqueue("C",1);
            Check(policy.Poll(c).Position == 3); policy.Remove(a); Check(policy.Poll(c).Position == 2);
            Check(policy.Poll(b).Expiry == 40000); policy.Remove(b);
            Throws(() => policy.Enqueue("B",1)); Throws(() => policy.Poll(b));
            now = 40000; policy.Remove(policy.Enqueue("B",1));
            Sample(65999); Sample(67999); Sample(69999); Check(policy.Poll(c).Expiry == 0);
            now++; Check(policy.Poll(c).Expiry == 75000);
        });
        Case("restart discards tickets and applies full initial hold", () => {
            Ready(); var t = policy.Enqueue("A",1); Check(policy.Poll(t).Expiry > now);
            policy = new Admission(settings, () => now); Throws(() => policy.Poll(t));
            Sample(65000); Sample(67000); Sample(69000); Reason("Startup spacing"); now = 70000; Reason("Ready");
        });
        Case("session and identity bounds", () => {
            Throws(() => policy.Enqueue(null,1)); Throws(() => policy.Enqueue("S-1-5-7",1));
            Throws(() => policy.Enqueue("A",0)); var t = policy.Enqueue("A",1);
            Throws(() => policy.Enqueue("A",1)); policy.Enqueue("A",2); policy.Remove(t); policy.Enqueue("A",1);
        });
        Case("32 simultaneous waiters and status", () => {
            int accepted = 0;
            Parallel.For(0, 100, i => {
                try { policy.Enqueue("A",i+1); System.Threading.Interlocked.Increment(ref accepted); }
                catch (InvalidOperationException) { }
            });
            Check(accepted == 32 && policy.Status().Depth == 32);
        });
        Case("simultaneous polls issue a single grant", () => {
            Ready();
            var tickets = Enumerable.Range(1,32).Select(i => policy.Enqueue("A",i)).ToArray();
            int granted = 0;
            Parallel.ForEach(tickets, t => { if (policy.Poll(t).Expiry > now) System.Threading.Interlocked.Increment(ref granted); });
            Check(granted == 1 && policy.Status().Depth == 31);
        });
        Case("expired wait removed", () => {
            var t = policy.Enqueue("A",1); now = 1800000; Throws(() => policy.Poll(t)); Check(policy.Status().Depth == 0);
        });
        Case("shutdown invalidates waiters and refuses new requests", () => {
            Ready(); var t = policy.Enqueue("A",1); policy.Stop();
            Throws(() => policy.Poll(t)); Throws(() => policy.Enqueue("B",1)); Check(policy.Status().Depth == 0);
        });
        Case("expiry and impossible grant", () => {
            Check(Protocol.ValidGrant(6000,1000)); Check(!Protocol.ValidGrant(6000,6000));
            Check(!Protocol.ValidGrant(6001,1000)); Check(!Protocol.ValidGrant(-1,1000));
        });
        Case("version and fixed request grammar", () => {
            Check(Protocol.Request(Protocol.Launch).Length == 4);
            Check(Protocol.Operation(Protocol.Request(Protocol.Status)) == Protocol.Status);
            Throws(() => Protocol.Operation(new byte[] {82,75,2,1}));
            Throws(() => Protocol.Operation(new byte[] {82,75,1,99}));
            Throws(() => Protocol.Operation(new byte[3]));
        });
        Case("argument preservation", () => {
            Check(Target.Arguments(new[] {"","plain","a b","a\"b","ends\\","\\\""}) ==
                    "\"\" \"plain\" \"a b\" \"a\\\"b\" \"ends\\\\\" \"\\\\\\\"\"");
        });
        Case("shell target validation before connection", () => {
            foreach (var ext in new[] {".lnk",".ahk",".bat",".cmd"})
                Throws(() => Target.Validate(@"C:\local\app" + ext, new[] {"arg"}));
            foreach (var path in new[] { @"\\server\dir\x.exe", @"C:rel.exe", @"\root.exe", "relative.exe",
                    @"\\?\C:\file.exe", @"C:\app.exe:stream.exe", @"C:\f.txt" })
                Throws(() => Target.Validate(path,new string[0]));
        });
        Console.WriteLine("{0} portable cases passed", count);
        return 0;
    }
}
