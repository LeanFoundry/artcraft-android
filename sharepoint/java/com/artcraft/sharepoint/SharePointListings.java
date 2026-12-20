package com.artcraft.sharepoint;

import java.util.HashMap;
import java.util.Map;
import java.util.concurrent.Executor;
import java.util.function.LongSupplier;

/**
 * Graph listings fetched off the picker's thread. The file picker gives a provider little time:
 * its Recent view drops a root that answers late, so a listing that waits on Graph shows up
 * only after a pull to refresh. {@link #get} answers at once with what it has (nothing, or the
 * last rows) and a loading flag, fetches in the background, then calls {@code changed} so the
 * picker asks again and gets the rows.
 */
final class SharePointListings<T> {
    interface Fetch<T> {
        T run() throws Exception;
    }

    static final class Listing<T> {
        final T rows;
        final boolean loading;
        final Exception error;

        Listing(T rows, boolean loading, Exception error) {
            this.rows = rows;
            this.loading = loading;
            this.error = error;
        }
    }

    private static final class Entry<T> {
        T rows;
        Exception error;
        long fetchedAt;
        boolean fetched, inFlight;
    }

    private final Map<String, Entry<T>> entries = new HashMap<>();
    private final Executor executor;
    private final long freshMs;
    private final LongSupplier clock;

    /** Rows younger than {@code freshMs} are served without a refetch (the picker's re-query after {@code changed}). */
    SharePointListings(Executor executor, long freshMs, LongSupplier clock) {
        this.executor = executor;
        this.freshMs = freshMs;
        this.clock = clock;
    }

    /** The next {@link #get} fetches again (a pull to refresh); until it answers, the old rows stay. */
    synchronized void invalidate(String key) {
        Entry<T> entry = entries.get(key);
        if (entry != null) entry.fetched = false;
    }

    /** A failed fetch's error is returned once; the next call (a pull to refresh) fetches again. */
    synchronized Listing<T> get(String key, Fetch<T> fetch, Runnable changed) {
        Entry<T> entry = entries.computeIfAbsent(key, k -> new Entry<>());
        Exception error = entry.error;
        entry.error = null;
        boolean stale = !entry.fetched || clock.getAsLong() - entry.fetchedAt >= freshMs;
        if (error == null && stale && !entry.inFlight) {
            entry.inFlight = true;
            executor.execute(() -> {
                T rows = null;
                Exception failed = null;
                try {
                    rows = fetch.run();
                } catch (Exception e) {
                    failed = e;
                }
                synchronized (this) {
                    entry.inFlight = false;
                    if (failed == null) {
                        entry.rows = rows;
                        entry.fetched = true;
                        entry.fetchedAt = clock.getAsLong();
                    } else {
                        entry.error = failed;
                    }
                }
                changed.run();
            });
        }
        return new Listing<>(entry.rows, entry.inFlight, error);
    }
}
