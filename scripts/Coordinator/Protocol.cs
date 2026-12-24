using System;
using System.IO;
using System.IO.Pipes;
using System.Threading.Tasks;

namespace RdpWrapKit.Coordinator
{
    internal static class Protocol
    {
        internal const byte Status = 1, Launch = 2, Poll = 3, Received = 6;
        internal const int ReplySize = 256;
        const byte Success = 4, Error = 5;

        internal static byte[] Request(byte operation) { return new byte[] { 82, 75, 1, operation }; }

        static void Header(byte[] frame)
        {
            if (frame.Length < 4 || frame[0] != 82 || frame[1] != 75 || frame[2] != 1)
                throw new InvalidDataException("Invalid coordinator protocol version.");
        }

        internal static byte Operation(byte[] frame)
        {
            Header(frame);
            if (frame.Length != 4 || (frame[3] != Received && (frame[3] < Status || frame[3] > Poll)))
                throw new InvalidDataException("Invalid coordinator operation.");
            return frame[3];
        }

        internal static byte[] Reply(Snapshot s, bool error = false)
        {
            var bytes = new byte[ReplySize];
            using (var writer = new BinaryWriter(new MemoryStream(bytes)))
            {
                writer.Write(Request(error ? Error : Success));
                writer.Write(s.Cpu); writer.Write(s.Available); writer.Write(s.Total);
                writer.Write(s.Age); writer.Write(s.Depth); writer.Write(s.Position); writer.Write(s.Expiry);
                writer.Write(s.Reason);
            }
            return bytes;
        }

        internal static Snapshot Decode(byte[] frame)
        {
            Header(frame);
            if (frame.Length != ReplySize || (frame[3] != Success && frame[3] != Error))
                throw new InvalidDataException("Invalid coordinator response.");
            using (var reader = new BinaryReader(new MemoryStream(frame, 4, frame.Length - 4)))
            {
                var s = new Snapshot { Cpu = reader.ReadDouble(), Available = reader.ReadInt64(),
                    Total = reader.ReadInt64(), Age = reader.ReadInt64(), Depth = reader.ReadInt32(),
                    Position = reader.ReadInt32(), Expiry = reader.ReadInt64(), Reason = reader.ReadString() };
                if (frame[3] == Error) throw new InvalidOperationException(s.Reason);
                return s;
            }
        }

        internal static bool ValidGrant(long expiry, long now)
        {
            return expiry > now && expiry - now <= Admission.Lifetime;
        }
    }

    internal static class Wire
    {
        internal const int Timeout = 4000;

        // A single deadline covers all fragments, including a peer dribbling bytes.
        internal static byte[] Read(PipeStream pipe, int size)
        {
            var bytes = new byte[size];
            int read = 0;
            long deadline = Platform.Now() + Timeout;
            while (read < size)
            {
                var operation = pipe.ReadAsync(bytes, read, size - read);
                Wait(pipe, operation, deadline);
                int received = operation.GetAwaiter().GetResult();
                if (received == 0) throw new EndOfStreamException("Coordinator connection closed.");
                read += received;
            }
            return bytes;
        }

        internal static void Write(PipeStream pipe, byte[] bytes)
        {
            var operation = pipe.WriteAsync(bytes, 0, bytes.Length);
            Wait(pipe, operation, Platform.Now() + Timeout);
            operation.GetAwaiter().GetResult();
        }

        static void Wait(PipeStream pipe, Task operation, long deadline)
        {
            // The task completes EndRead/EndWrite even after a timeout closes the pipe,
            // releasing Framework's pinned native overlapped buffer.
            int remaining = (int)Math.Max(0, deadline - Platform.Now());
            if (operation.IsCompleted || Task.WaitAny(new[] { operation }, remaining) >= 0) return;
            Endpoint.Cancel(pipe);
            // Finish cancellation before a server instance is reused for another client.
            try { operation.GetAwaiter().GetResult(); }
            catch (IOException) { }
            catch (OperationCanceledException) { }
            throw new TimeoutException("Coordinator pipe operation timed out.");
        }
    }
}
