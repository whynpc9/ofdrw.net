using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;
using Ofdrw.Net.Packaging.Archive;

namespace Ofdrw.Net.Packaging.Preflight;

// ZipArchive may wrap an underlying IOException as InvalidDataException. Preserve the caller's ordinary I/O failure.
internal sealed class ReadOnlyBorrow : Stream
{
    private readonly Stream source;
    internal ReadOnlyBorrow(Stream source) { this.source = source; }
    internal ExceptionDispatchInfo? Failure { get; private set; }
    private T Io<T>(Func<T> action)
    {
        try { return action(); }
        catch (IOException ex) { Failure = ExceptionDispatchInfo.Capture(ex); throw; }
    }
    public override bool CanRead => source.CanRead;
    public override bool CanSeek => source.CanSeek;
    public override bool CanWrite => false;
    public override long Length => Io(() => source.Length);
    public override long Position { get => Io(() => source.Position); set => Io(() => { source.Position = value; return 0; }); }
    public override int Read(byte[] buffer, int offset, int count) => Io(() => source.Read(buffer, offset, count));
    public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
    {
        try { return await source.ReadAsync(buffer, offset, count, cancellationToken).ConfigureAwait(false); }
        catch (IOException ex) { Failure = ExceptionDispatchInfo.Capture(ex); throw; }
    }
    public override long Seek(long offset, SeekOrigin origin)
    {
        // ZIP probing a too-short input is malformed data, rather than an underlying transport failure.
        var start = origin == SeekOrigin.Begin ? 0 : origin == SeekOrigin.Current ? Position : Length;
        if (offset < -start) throw new InvalidDataException("ZIP seek precedes input.");
        return Io(() => source.Seek(offset, origin));
    }
    public override void Flush() => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}

internal readonly struct PreflightPackageLoadResult
{
    internal PreflightPackageLoadResult(OfdPackageArchive? archive, bool isLimitFailure, string? failureReason)
    {
        Archive = archive;
        IsLimitFailure = isLimitFailure;
        FailureReason = failureReason;
    }

    internal OfdPackageArchive? Archive { get; }
    internal bool IsLimitFailure { get; }
    internal string? FailureReason { get; }
    internal bool Succeeded => Archive != null;
}

/// <summary>
/// Immutable captured package bytes shared across one bounded preflight/assessment run, caching decoded
/// <see cref="OfdPackageArchive"/> instances by archive load limits while leaving per-consumer XML budgets independent.
/// </summary>
internal sealed class PreflightPackageSnapshot
{
    private readonly object sync = new object();
    private readonly Dictionary<LoadCacheKey, PreflightPackageLoadResult> cache = new Dictionary<LoadCacheKey, PreflightPackageLoadResult>();
    private string? sha256;

    private PreflightPackageSnapshot(byte[] bytes, string? sha256, bool exceededInputLimit)
    {
        Bytes = bytes;
        this.sha256 = sha256;
        ExceededInputLimit = exceededInputLimit;
    }

    internal byte[] Bytes { get; }
    internal long ByteLength => Bytes.LongLength;
    internal bool ExceededInputLimit { get; }

    internal string Sha256
    {
        get
        {
            if (sha256 == null)
            {
                using var hash = SHA256.Create();
                sha256 = BitConverter.ToString(hash.ComputeHash(Bytes)).Replace("-", string.Empty).ToLowerInvariant();
            }

            return sha256;
        }
    }

    internal static PreflightPackageSnapshot FromBytes(byte[] bytes, string? sha256 = null)
    {
        if (bytes == null) throw new ArgumentNullException(nameof(bytes));
        return new PreflightPackageSnapshot(bytes, sha256, exceededInputLimit: false);
    }

    internal static PreflightPackageSnapshot CreateOversizeMarker() =>
        new PreflightPackageSnapshot(Array.Empty<byte>(), sha256: null, exceededInputLimit: true);

    internal static async Task<PreflightPackageSnapshot?> TryCaptureAsync(
        Stream input,
        long maxInputBytes,
        bool computeSha256,
        CancellationToken cancellationToken)
    {
        if (input == null) throw new ArgumentNullException(nameof(input));
        if (!input.CanRead || !input.CanSeek || input.Position != 0)
            throw new ArgumentException("A readable, seekable input at position zero is required.", nameof(input));
        if (maxInputBytes <= 0) throw new ArgumentOutOfRangeException(nameof(maxInputBytes));

        cancellationToken.ThrowIfCancellationRequested();
        using var borrowed = new ReadOnlyBorrow(input);
        try
        {
            if (borrowed.Length > maxInputBytes) return null;
            using var copy = new MemoryStream();
            using var hash = computeSha256 ? SHA256.Create() : null;
            var buffer = new byte[81920];
            int count;
            while ((count = await borrowed.ReadAsync(buffer, 0, buffer.Length, cancellationToken).ConfigureAwait(false)) != 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (count > maxInputBytes - copy.Length) return null;
                hash?.TransformBlock(buffer, 0, count, buffer, 0);
                copy.Write(buffer, 0, count);
            }

            string? digest = null;
            if (hash != null)
            {
                hash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                digest = BitConverter.ToString(hash.Hash!).Replace("-", string.Empty).ToLowerInvariant();
            }

            return new PreflightPackageSnapshot(copy.ToArray(), digest, exceededInputLimit: false);
        }
        catch (InvalidDataException) when (borrowed.Failure != null)
        {
            borrowed.Failure.Throw();
            throw;
        }
        finally
        {
            if (input.CanSeek) input.Position = 0;
        }
    }

    internal async Task<PreflightPackageLoadResult> LoadArchiveAsync(
        OfdPackageLoadOptions loadOptions,
        CancellationToken cancellationToken)
    {
        if (loadOptions == null) throw new ArgumentNullException(nameof(loadOptions));
        OfdPackageLoader.ValidateOptions(loadOptions);
        cancellationToken.ThrowIfCancellationRequested();

        if (ExceededInputLimit || Bytes.LongLength > loadOptions.MaxInputBytes)
        {
            return new PreflightPackageLoadResult(null, isLimitFailure: true, "InputBudgetExceeded");
        }

        var key = LoadCacheKey.From(loadOptions);
        lock (sync)
        {
            if (cache.TryGetValue(key, out var cached)) return cached;
        }

        PreflightPackageLoadResult result;
        try
        {
            using var stream = new MemoryStream(Bytes, writable: false);
            var archive = await new OfdPackageLoader().LoadAsync(stream, loadOptions, cancellationToken).ConfigureAwait(false);
            result = new PreflightPackageLoadResult(archive, isLimitFailure: false, failureReason: null);
        }
        catch (InvalidDataException ex)
        {
            var isLimit = OfdPackageLoader.IsLimitFailure(ex);
            result = new PreflightPackageLoadResult(null, isLimit, isLimit ? "InputBudgetExceeded" : "InputRejected");
        }

        lock (sync)
        {
            if (!cache.TryGetValue(key, out var existing))
            {
                cache[key] = result;
                return result;
            }

            return existing;
        }
    }

    internal OfdPackageArchive? TryGetCachedArchive(OfdPackageLoadOptions loadOptions)
    {
        if (loadOptions == null) throw new ArgumentNullException(nameof(loadOptions));
        var key = LoadCacheKey.From(loadOptions);
        lock (sync)
        {
            return cache.TryGetValue(key, out var cached) ? cached.Archive : null;
        }
    }

    private readonly struct LoadCacheKey : IEquatable<LoadCacheKey>
    {
        private readonly long maxInputBytes;
        private readonly int maxEntryCount;
        private readonly long maxEntryUncompressedBytes;
        private readonly long maxTotalUncompressedBytes;
        private readonly double maxCompressionRatio;

        private LoadCacheKey(
            long maxInputBytes,
            int maxEntryCount,
            long maxEntryUncompressedBytes,
            long maxTotalUncompressedBytes,
            double maxCompressionRatio)
        {
            this.maxInputBytes = maxInputBytes;
            this.maxEntryCount = maxEntryCount;
            this.maxEntryUncompressedBytes = maxEntryUncompressedBytes;
            this.maxTotalUncompressedBytes = maxTotalUncompressedBytes;
            this.maxCompressionRatio = maxCompressionRatio;
        }

        internal static LoadCacheKey From(OfdPackageLoadOptions options) => new LoadCacheKey(
            options.MaxInputBytes,
            options.MaxEntryCount,
            options.MaxEntryUncompressedBytes,
            options.MaxTotalUncompressedBytes,
            options.MaxCompressionRatio);

        public bool Equals(LoadCacheKey other) =>
            maxInputBytes == other.maxInputBytes &&
            maxEntryCount == other.maxEntryCount &&
            maxEntryUncompressedBytes == other.maxEntryUncompressedBytes &&
            maxTotalUncompressedBytes == other.maxTotalUncompressedBytes &&
            maxCompressionRatio.Equals(other.maxCompressionRatio);

        public override bool Equals(object? obj) => obj is LoadCacheKey other && Equals(other);

        public override int GetHashCode()
        {
            unchecked
            {
                var hash = maxInputBytes.GetHashCode();
                hash = (hash * 397) ^ maxEntryCount;
                hash = (hash * 397) ^ maxEntryUncompressedBytes.GetHashCode();
                hash = (hash * 397) ^ maxTotalUncompressedBytes.GetHashCode();
                hash = (hash * 397) ^ maxCompressionRatio.GetHashCode();
                return hash;
            }
        }
    }
}
