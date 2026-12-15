using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Ofdrw.Net.Layout.Editing.Internal;
using Ofdrw.Net.Reader.Keywords;
using Ofdrw.Net.Reader.Keywords.Internal;

namespace Ofdrw.Net.Converter.Pdf.Geometry;

internal static class OfdPrivateGeometryFactory
{
    internal readonly struct OwnedPathBudget
    {
        private readonly OfdPrivateSaveBootstrap bootstrap;

        internal OwnedPathBudget(OfdPrivateSaveBootstrap bootstrap) => this.bootstrap = bootstrap;

        internal void Decompose(int characters, CancellationToken token)
            => bootstrap.ReservePathDecomposition(characters, token);

        internal void Lookup(int characters, int previousLinks, CancellationToken token)
            => bootstrap.ReservePathLookup(characters, previousLinks, token);

        internal void AdmitLink(string linkPath, CancellationToken token)
            => bootstrap.AdmitConfiguredString(linkPath, token);
    }

    internal static Task ReplaceFileAsync(
        string inputPath,
        string outputPath,
        string keyword,
        string replacement,
        IReadOnlyList<OfdTrustedEmbeddedFontIdentity> trustedFonts,
        IReadOnlyList<int>? pages,
        Func<string, OwnedPathBudget, CancellationToken, string> resolveCanonicalPath,
        CancellationToken token)
    {
        if (trustedFonts is null) throw new ArgumentNullException(nameof(trustedFonts));
        if (resolveCanonicalPath is null) throw new ArgumentNullException(nameof(resolveCanonicalPath));

        var fonts = trustedFonts.ToArray();
        var pageArray = pages?.ToArray();
        var bootstrap = OfdPrivateSaveBootstrap.Create(512L * 1024 * 1024, fonts.Length, pageArray?.Length ?? 0, token);
        try
        {
            bootstrap.Configure(inputPath, outputPath, keyword, replacement, token);
            var budget = new OwnedPathBudget(bootstrap);
            var canonicalInput = resolveCanonicalPath(inputPath, budget, token);
            var canonicalOutput = resolveCanonicalPath(outputPath, budget, token);
            bootstrap.RequireDistinctCanonicalPaths(canonicalInput, canonicalOutput, token);
            for (var i = 0; i < fonts.Length; i++)
                bootstrap.AdmitConfiguredString(fonts[i].Sha256, token);

            Task<Task<OfdPrivateSaveResult>> queued;
            Task<Task<OfdPrivateSaveResult>> Queue() => Task.Factory.StartNew(() =>
            {
                token.ThrowIfCancellationRequested();
                // First provider construction occurs on the fixed default worker;
                // initial models remain wholly inside the actual Layout/Reader job.
                var host = Create(bootstrap, fonts);
                return bootstrap.ExecuteAsync(host, inputPath, outputPath, keyword, replacement, pageArray, token);
            }, CancellationToken.None, TaskCreationOptions.DenyChildAttach, TaskScheduler.Default);

            if (ExecutionContext.IsFlowSuppressed())
                queued = Queue();
            else
            {
                // Synchronous queue only; restore the caller's flow before any
                // await or asynchronous completion/disposal continuation.
                using (ExecutionContext.SuppressFlow())
                    queued = Queue();
            }

            return FinishPrivateDispatchAsync(queued.Unwrap(), bootstrap);
        }
        catch (Exception error)
        {
            bootstrap.RecordFailure(error);
            try { bootstrap.Dispose(); } catch { }
            throw;
        }
    }

    private static async Task FinishPrivateDispatchAsync(Task<OfdPrivateSaveResult> work, OfdPrivateSaveBootstrap bootstrap)
    {
        Exception? primary = null;
        try { _ = await work.ConfigureAwait(false); }
        catch (Exception error) { bootstrap.RecordFailure(error); primary = error; throw; }
        finally { if (primary is null) bootstrap.Dispose(); else { try { bootstrap.Dispose(); } catch { } } }
    }

    internal static OfdPrivateGeometryHost Create(OfdPrivateSaveBootstrap bootstrap,
        OfdTrustedEmbeddedFontIdentity[] concreteCopiedIdentities)
    {
        if (bootstrap is null) throw new ArgumentNullException(nameof(bootstrap));
        if (concreteCopiedIdentities is null) throw new ArgumentNullException(nameof(concreteCopiedIdentities));
        var count = concreteCopiedIdentities.Length;
        if (count > OfdTrustedEmbeddedFontGeometryProvider.MaximumTrustedIdentities)
            throw new ArgumentOutOfRangeException(nameof(concreteCopiedIdentities));
        // Bootstrap enforces its original preparation token in addition to this
        // per-call token and reserves fixed host/facade/session metadata and the
        // bounded identity dictionary/array before any copies or provider objects.
        bootstrap.ReserveHostConstruction(count, default);
        NoHooksHost? host = null;
        try
        {
            var frozen = new OfdTrustedEmbeddedFontIdentity[count];
            for (var i = 0; i < count; i++)
                frozen[i] = concreteCopiedIdentities[i] ?? throw new ArgumentException("Null trusted identity.");
            host = new NoHooksHost(frozen);
            return new OfdPrivateGeometryHost(bootstrap, host);
        }
        catch
        {
            // Bootstrap retires the ticket/context first. Cleanup cannot replace
            // construction/registration failure; the worker sees the primary.
            try { bootstrap.Dispose(); } catch { }
            try { host?.Dispose(); } catch { }
            throw;
        }
    }

    private sealed class NoHooksHost : OfdOwnedGlyphGeometryHost
    {
        private enum State { Fresh, Opening, Open, Failed, Closed, Disposed }
        private readonly OfdTrustedEmbeddedFontGeometryProvider provider;
        private OfdTrustedEmbeddedFontGeometryProvider.Session? session;
        private State state;
        internal NoHooksHost(OfdTrustedEmbeddedFontIdentity[] frozen)
            => provider = new OfdTrustedEmbeddedFontGeometryProvider(frozen);

        internal override void Open(OfdGlyphGeometryLimits limits, CancellationToken token)
        {
            if (state != State.Fresh) throw new InvalidOperationException("Owned host cannot be reopened.");
            state = State.Opening;
            try
            {
                session = (OfdTrustedEmbeddedFontGeometryProvider.Session)provider.OpenSession(limits, token);
                state = State.Open;
            }
            catch { state = State.Failed; throw; }
        }
        internal override OfdGlyphGeometry Measure(OfdGlyphGeometryRequest request, CancellationToken token)
        {
            if (state != State.Open || session is null) throw new InvalidOperationException("Owned host is not open.");
            try { return session.Measure(request, token); }
            catch { state = State.Failed; throw; }
        }
        internal override OfdGlyphGeometryStatistics ReadStatistics()
        {
            if (state != State.Open || session is null) throw new InvalidOperationException("Owned host is not open.");
            try { return session.Statistics; }
            catch { state = State.Failed; throw; }
        }
        internal override void Close()
        {
            if (state is not (State.Open or State.Failed)) throw new InvalidOperationException("Owned host is already closed or unused.");
            // Retire the actual session before its Dispose. The Reader caller
            // issues closed-host authority only after this returns and final
            // Q2/P0 + snapshot-byte comparisons succeed.
            var closing = session; session = null; state = State.Closed;
            try { closing?.Dispose(); }
            catch { state = State.Failed; throw; }
        }
        public override void Dispose()
        {
            if (state == State.Disposed) return;
            var closing = session; session = null; state = State.Disposed;
            closing?.Dispose();
        }
    }
}
