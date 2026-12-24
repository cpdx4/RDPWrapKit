using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.IO.Pipes;
using ServiceBase = System.ServiceProcess.ServiceBase;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace RdpWrapKit.Coordinator
{
    internal sealed class CoordinatorService : ServiceBase
    {
        readonly ManualResetEvent stop = new ManualResetEvent(false);
        readonly List<NamedPipeServerStream> pipes = new List<NamedPipeServerStream>();
        Admission admission;
        Thread sampleThread;

        internal CoordinatorService() { ServiceName = Endpoint.ServiceName; AutoLog = false; }

        internal static Settings Configuration()
        {
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "coordinator.json");
            try
            {
                using (var file = File.OpenRead(path))
                {
                    if (file.Length > 4096) throw new InvalidDataException("File exceeds 4096 bytes.");
                    using (var reader = new StreamReader(file, new UTF8Encoding(false, true)))
                        return Settings.Parse(reader.ReadToEnd());
                }
            }
            catch (Exception e) { throw new InvalidDataException("Check " + path + ". " + e.Message, e); }
        }

        protected override void OnStart(string[] args)
        {
            try { admission = new Admission(Configuration(), Platform.Now); }
            catch { ExitCode = 13; throw; } // ERROR_INVALID_DATA in SCM
            try
            {
                for (int i = 0; i < Endpoint.Instances; i++) pipes.Add(Endpoint.Listen(i == 0));
                foreach (var pipe in pipes) Accept(pipe);
            }
            catch { foreach (var pipe in pipes) pipe.Dispose(); throw; }
            sampleThread = Background(delegate {
                var sampler = new Platform.Sampler();
                do { sampler.Sample(admission); } while (!stop.WaitOne(2000));
            });
        }

        static Thread Background(ThreadStart body)
        {
            var thread = new Thread(body) { IsBackground = true };
            thread.Start();
            return thread;
        }

        async void Accept(NamedPipeServerStream pipe)
        {
            try
            {
                while (!stop.WaitOne(0))
                {
                    try
                    {
                        await Task.Factory.FromAsync(pipe.BeginWaitForConnection, pipe.EndWaitForConnection, null).ConfigureAwait(false);
                    }
                    catch (IOException e)
                    {
                        if (stop.WaitOne(0)) return;
                        int code = e.HResult & 0xffff;
                        if (code != 109 && code != 232 && code != 233) throw;
                        Endpoint.Disconnect(pipe);
                        continue;
                    }
                    if (stop.WaitOne(0)) return;
                    await Task.Factory.StartNew(() => Serve(pipe), CancellationToken.None,
                        TaskCreationOptions.LongRunning, TaskScheduler.Default).ConfigureAwait(false);
                    if (!stop.WaitOne(0)) pipe.Disconnect();
                }
            }
            catch (Exception e)
            {
                if (!stop.WaitOne(0)) Environment.FailFast("Coordinator pipe listener failed.", e);
            }
        }

        static void Finish(NamedPipeServerStream pipe, Snapshot result, bool error = false)
        {
            Wire.Write(pipe, Protocol.Reply(result, error));
            // Explicit disconnect discards unread data. Wait for receipt or closure with the same bounded deadline.
            if (Protocol.Operation(Wire.Read(pipe, 4)) != Protocol.Received)
                throw new InvalidDataException("Expected a final receipt.");
        }

        void Serve(NamedPipeServerStream pipe)
        {
            Ticket ticket = null;
            try
            {
                byte operation = Protocol.Operation(Wire.Read(pipe, 4));
                var caller = Endpoint.Identify(pipe);
                if (operation == Protocol.Status) { Finish(pipe, admission.Status()); return; }
                if (operation != Protocol.Launch) throw new InvalidDataException("Expected launch or status request.");
                ticket = admission.Enqueue(caller.Sid, caller.Session);
                Snapshot reply = admission.Poll(ticket, false);
                while (!stop.WaitOne(0))
                {
                    if (reply.Expiry != 0) { Finish(pipe, reply); return; }
                    Wire.Write(pipe, Protocol.Reply(reply));
                    if (Protocol.Operation(Wire.Read(pipe, 4)) != Protocol.Poll) throw new InvalidDataException("Expected poll.");
                    reply = admission.Poll(ticket);
                }
            }
            catch (InvalidOperationException e)
            {
                if (!stop.WaitOne(0))
                {
                    try { Finish(pipe, new Snapshot { Reason = e.Message }, true); }
                    catch (InvalidDataException) { }
                    catch (IOException) { }
                    catch (TimeoutException) { }
                    catch (InvalidOperationException) { }
                    catch (Win32Exception) { }
                }
            }
            catch (InvalidDataException) { }
            catch (IOException) { }
            catch (TimeoutException) { }
            catch (UnauthorizedAccessException) { }
            catch (Win32Exception) { }
            finally
            {
                if (ticket != null) admission.Remove(ticket);
            }
        }

        protected override void OnStop()
        {
            admission.Stop();
            stop.Set();
            foreach (var pipe in pipes)
            {
                try { Endpoint.Disconnect(pipe); }
                finally { pipe.Dispose(); }
            }
            sampleThread.Join();
        }
    }
}
