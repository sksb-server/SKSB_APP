namespace SKSB_App.Core.Integration.Files;

// =========================================================================
// THREAD-SAFE SERVER-FILE CACHE + PENDING UPLOAD QUEUE (ONE FILE PER ROW)
// =========================================================================
/// <summary>
/// Tracks, per entity key, the server file payload of saved rows (<typeparamref name="TServerVal"/>, e.g. file id + name) and queues
/// local files (<typeparamref name="TPendingEntry"/>, e.g. path + source + signature) for saved rows (<typeparamref name="TServerKey"/>)
/// and unsaved draft rows (<typeparamref name="TNewKey"/>, e.g. a signature). One queued entry per key.
/// All members are thread-safe; <c>Drain*</c> removes entries and callers re-queue failures with <c>Requeue*</c>
/// (never overwriting a newer queue entry), or use <c>Snapshot*</c> + <c>RemovePendingFor*</c> to remove only after success.
/// </summary>
public sealed class PendingFileMap<TServerKey, TServerVal, TNewKey, TPendingEntry>
    where TServerKey : notnull
    where TNewKey : notnull
{
    private readonly object _sync = new();
    private readonly Dictionary<TServerKey, TServerVal> _server;
    private readonly Dictionary<TServerKey, TPendingEntry> _pendingSaved;
    private readonly Dictionary<TNewKey, TPendingEntry> _pendingNew;

    public PendingFileMap(IEqualityComparer<TServerKey>? serverComparer = null, IEqualityComparer<TNewKey>? newComparer = null)
    {
        _server = new(serverComparer);
        _pendingSaved = new(serverComparer);
        _pendingNew = new(newComparer);
    }

    // ---- server state --------------------------------------------------
    public void ClearServer()
    {
        lock (_sync) _server.Clear();
    }

    /// <summary>Atomically replaces the whole server cache.</summary>
    public void ReplaceServer(IEnumerable<KeyValuePair<TServerKey, TServerVal>> rows)
    {
        lock (_sync)
        {
            _server.Clear();
            foreach (var kv in rows) _server[kv.Key] = kv.Value;
        }
    }

    public void ClearServerWhere(Func<TServerKey, bool> predicate)
    {
        lock (_sync)
            foreach (var k in _server.Keys.Where(predicate).ToList()) _server.Remove(k);
    }

    /// <summary>Marks the row as saved on the server (<paramref name="value"/> carries the linked file, if any).</summary>
    public void RememberSavedRow(TServerKey key, TServerVal value)
    {
        lock (_sync) _server[key] = value;
    }

    public bool IsSavedRow(TServerKey key)
    {
        lock (_sync) return _server.ContainsKey(key);
    }

    public bool TryGetServer(TServerKey key, out TServerVal value)
    {
        lock (_sync)
        {
            if (_server.TryGetValue(key, out var v)) { value = v; return true; }
        }
        value = default!;
        return false;
    }

    public void ForgetServer(TServerKey key)
    {
        lock (_sync) _server.Remove(key);
    }

    // ---- pending uploads -----------------------------------------------
    public void QueueForSaved(TServerKey key, TPendingEntry entry)
    {
        lock (_sync) _pendingSaved[key] = entry;
    }

    public void QueueForNew(TNewKey key, TPendingEntry entry)
    {
        lock (_sync) _pendingNew[key] = entry;
    }

    public bool HasPendingForSaved(TServerKey key)
    {
        lock (_sync) return _pendingSaved.ContainsKey(key);
    }

    public bool HasPendingForNew(TNewKey key)
    {
        lock (_sync) return _pendingNew.ContainsKey(key);
    }

    /// <summary>Atomic row check: saved rows look at the saved queue, unsaved rows at the new-row queue.</summary>
    public bool HasPending(TServerKey savedKey, TNewKey newKey)
    {
        lock (_sync) return _server.ContainsKey(savedKey) ? _pendingSaved.ContainsKey(savedKey) : _pendingNew.ContainsKey(newKey);
    }

    public bool RemovePendingForSaved(TServerKey key)
    {
        lock (_sync) return _pendingSaved.Remove(key);
    }

    public bool RemovePendingForNew(TNewKey key)
    {
        lock (_sync) return _pendingNew.Remove(key);
    }

    /// <summary>Removes the saved-row entry only while it still equals <paramref name="entry"/> (a newer queue entry survives).</summary>
    public bool RemovePendingForSaved(TServerKey key, TPendingEntry entry)
    {
        lock (_sync)
            return _pendingSaved.TryGetValue(key, out var cur) && EqualityComparer<TPendingEntry>.Default.Equals(cur, entry) && _pendingSaved.Remove(key);
    }

    /// <summary>Removes the new-row entry only while it still equals <paramref name="entry"/>.</summary>
    public bool RemovePendingForNew(TNewKey key, TPendingEntry entry)
    {
        lock (_sync)
            return _pendingNew.TryGetValue(key, out var cur) && EqualityComparer<TPendingEntry>.Default.Equals(cur, entry) && _pendingNew.Remove(key);
    }

    public bool TryGetPendingForSaved(TServerKey key, out TPendingEntry entry)
    {
        lock (_sync) return _pendingSaved.TryGetValue(key, out entry!);
    }

    public bool TryGetPendingForNew(TNewKey key, out TPendingEntry entry)
    {
        lock (_sync) return _pendingNew.TryGetValue(key, out entry!);
    }

    public int PendingCount
    {
        get { lock (_sync) return _pendingSaved.Count + _pendingNew.Count; }
    }

    public bool HasAnyPending => PendingCount > 0;

    /// <summary>Copies the saved-row queue without removing anything.</summary>
    public List<KeyValuePair<TServerKey, TPendingEntry>> SnapshotSaved()
    {
        lock (_sync) return _pendingSaved.ToList();
    }

    /// <summary>Copies the new-row queue without removing anything.</summary>
    public List<KeyValuePair<TNewKey, TPendingEntry>> SnapshotNew()
    {
        lock (_sync) return _pendingNew.ToList();
    }

    /// <summary>Removes and returns queued saved-row uploads matching <paramref name="filter"/> (all when null).</summary>
    public List<KeyValuePair<TServerKey, TPendingEntry>> DrainSaved(Func<TServerKey, bool>? filter = null)
    {
        lock (_sync)
        {
            var items = _pendingSaved.Where(kv => filter == null || filter(kv.Key)).ToList();
            foreach (var kv in items) _pendingSaved.Remove(kv.Key);
            return items;
        }
    }

    /// <summary>Removes and returns queued new-row uploads matching <paramref name="filter"/> (all when null).</summary>
    public List<KeyValuePair<TNewKey, TPendingEntry>> DrainNew(Func<TNewKey, bool>? filter = null)
    {
        lock (_sync)
        {
            var items = _pendingNew.Where(kv => filter == null || filter(kv.Key)).ToList();
            foreach (var kv in items) _pendingNew.Remove(kv.Key);
            return items;
        }
    }

    /// <summary>Puts a drained saved-row upload back after a failed flush (does not overwrite a newer queue entry).</summary>
    public void RequeueSaved(TServerKey key, TPendingEntry entry)
    {
        lock (_sync) _pendingSaved.TryAdd(key, entry);
    }

    /// <summary>Puts a drained new-row upload back after a failed flush (does not overwrite a newer queue entry).</summary>
    public void RequeueNew(TNewKey key, TPendingEntry entry)
    {
        lock (_sync) _pendingNew.TryAdd(key, entry);
    }
}

// =========================================================================
// THREAD-SAFE SERVER-FILE CACHE + PENDING UPLOAD QUEUE (SEVERAL FILES PER ROW)
// =========================================================================
/// <summary>
/// Multi-file variant of <see cref="PendingFileMap{TServerKey,TServerVal,TNewKey,TPendingEntry}"/> for rows that carry
/// several files (claims, project file vault): keeps a list of server items and a list of pending items per key.
/// </summary>
public sealed class PendingFileListMap<TServerKey, TServerItem, TNewKey, TPendingItem>
    where TServerKey : notnull
    where TNewKey : notnull
{
    private readonly object _sync = new();
    private readonly Dictionary<TServerKey, List<TServerItem>> _server;
    private readonly Dictionary<TServerKey, List<TPendingItem>> _pendingSaved;
    private readonly Dictionary<TNewKey, List<TPendingItem>> _pendingNew;

    public PendingFileListMap(IEqualityComparer<TServerKey>? serverComparer = null, IEqualityComparer<TNewKey>? newComparer = null)
    {
        _server = new(serverComparer);
        _pendingSaved = new(serverComparer);
        _pendingNew = new(newComparer);
    }

    // ---- server state --------------------------------------------------
    public void ClearServer()
    {
        lock (_sync) _server.Clear();
    }

    /// <summary>Marks the row as saved on the server with its linked files (may be empty).</summary>
    public void RememberSavedRow(TServerKey key, IEnumerable<TServerItem> items)
    {
        lock (_sync) _server[key] = items.ToList();
    }

    public bool IsSavedRow(TServerKey key)
    {
        lock (_sync) return _server.ContainsKey(key);
    }

    /// <summary>Copy of the server-linked items (empty when none / unknown).</summary>
    public List<TServerItem> GetServerItems(TServerKey key)
    {
        lock (_sync) return _server.TryGetValue(key, out var l) ? l.ToList() : new List<TServerItem>();
    }

    public void ForgetServer(TServerKey key)
    {
        lock (_sync) _server.Remove(key);
    }

    // ---- queue ---------------------------------------------------------
    /// <summary>Queues an item for a saved row; existing items matching <paramref name="isSame"/> are replaced (in place when asked).</summary>
    public void QueueForSaved(TServerKey key, TPendingItem item, Func<TPendingItem, bool>? isSame = null, bool replaceInPlace = false)
    {
        lock (_sync) Enqueue(_pendingSaved, key, item, isSame, replaceInPlace);
    }

    /// <summary>Queues an item for an unsaved row; existing items matching <paramref name="isSame"/> are replaced.</summary>
    public void QueueForNew(TNewKey key, TPendingItem item, Func<TPendingItem, bool>? isSame = null, bool replaceInPlace = false)
    {
        lock (_sync) Enqueue(_pendingNew, key, item, isSame, replaceInPlace);
    }

    private static void Enqueue<TKey>(Dictionary<TKey, List<TPendingItem>> map, TKey key, TPendingItem item, Func<TPendingItem, bool>? isSame, bool inPlace)
        where TKey : notnull
    {
        if (!map.TryGetValue(key, out var list)) map[key] = list = new List<TPendingItem>();
        if (isSame != null)
        {
            int idx = list.FindIndex(p => isSame(p));
            if (inPlace && idx >= 0)
            {
                list[idx] = item;
                for (int i = list.Count - 1; i > idx; i--)
                    if (isSame(list[i])) list.RemoveAt(i);
                return;
            }
            list.RemoveAll(p => isSame(p));
        }
        list.Add(item);
    }

    public List<TPendingItem> GetPendingForSaved(TServerKey key)
    {
        lock (_sync) return _pendingSaved.TryGetValue(key, out var l) ? l.ToList() : new List<TPendingItem>();
    }

    public List<TPendingItem> GetPendingForNew(TNewKey key)
    {
        lock (_sync) return _pendingNew.TryGetValue(key, out var l) ? l.ToList() : new List<TPendingItem>();
    }

    /// <summary>All queued new-row items of every key.</summary>
    public List<TPendingItem> GetAllPendingForNew()
    {
        lock (_sync) return _pendingNew.Values.SelectMany(l => l).ToList();
    }

    public int CountForSaved(TServerKey key, Func<TPendingItem, bool>? filter = null)
    {
        lock (_sync)
            return _pendingSaved.TryGetValue(key, out var l) ? (filter == null ? l.Count : l.Count(filter)) : 0;
    }

    public int CountForNew(TNewKey key)
    {
        lock (_sync) return _pendingNew.TryGetValue(key, out var l) ? l.Count : 0;
    }

    public bool HasPendingForSaved(TServerKey key) => CountForSaved(key) > 0;

    public bool HasPendingForNew(TNewKey key) => CountForNew(key) > 0;

    public bool HasAnyPendingForNew
    {
        get { lock (_sync) return _pendingNew.Values.Any(l => l.Count > 0); }
    }

    public bool RemovePendingForSaved(TServerKey key, Func<TPendingItem, bool> match)
    {
        lock (_sync) return RemoveFrom(_pendingSaved, key, match);
    }

    public bool RemovePendingForNew(TNewKey key, Func<TPendingItem, bool> match)
    {
        lock (_sync) return RemoveFrom(_pendingNew, key, match);
    }

    /// <summary>Removes matching items from every unsaved-row queue (regardless of key).</summary>
    public bool RemovePendingForNewAny(Func<TPendingItem, bool> match)
    {
        lock (_sync)
        {
            bool any = false;
            foreach (var key in _pendingNew.Keys.ToList()) any |= RemoveFrom(_pendingNew, key, match);
            return any;
        }
    }

    private static bool RemoveFrom<TKey>(Dictionary<TKey, List<TPendingItem>> map, TKey key, Func<TPendingItem, bool> match)
        where TKey : notnull
    {
        if (!map.TryGetValue(key, out var list)) return false;
        bool any = list.RemoveAll(p => match(p)) > 0;
        if (list.Count == 0) map.Remove(key);
        return any;
    }

    /// <summary>Removes the first queued item equal to <paramref name="item"/> (saved queue first, then new-row queue).</summary>
    public bool RemovePendingItem(TPendingItem item)
    {
        lock (_sync) return RemoveOne(_pendingSaved, item) || RemoveOne(_pendingNew, item);
    }

    private static bool RemoveOne<TKey>(Dictionary<TKey, List<TPendingItem>> map, TPendingItem item) where TKey : notnull
    {
        foreach (var kv in map)
        {
            int i = kv.Value.IndexOf(item);
            if (i < 0) continue;
            kv.Value.RemoveAt(i);
            if (kv.Value.Count == 0) map.Remove(kv.Key);
            return true;
        }
        return false;
    }

    /// <summary>Replaces a queued item in place (e.g. doc-type change).</summary>
    public bool ReplacePendingItem(TPendingItem oldItem, TPendingItem newItem)
    {
        lock (_sync) return ReplaceIn(_pendingSaved, oldItem, newItem) || ReplaceIn(_pendingNew, oldItem, newItem);
    }

    private static bool ReplaceIn<TKey>(Dictionary<TKey, List<TPendingItem>> map, TPendingItem oldItem, TPendingItem newItem) where TKey : notnull
    {
        foreach (var list in map.Values)
        {
            int i = list.IndexOf(oldItem);
            if (i < 0) continue;
            list[i] = newItem;
            return true;
        }
        return false;
    }

    /// <summary>Moves the unsaved-row queue from <paramref name="oldKey"/> to <paramref name="newKey"/>, remapping each item (merged when the new key already has items).</summary>
    public void RekeyNew(TNewKey oldKey, TNewKey newKey, Func<TPendingItem, TPendingItem> remap)
    {
        lock (_sync)
        {
            if (!_pendingNew.Remove(oldKey, out var moved)) return;
            if (!_pendingNew.TryGetValue(newKey, out var target)) _pendingNew[newKey] = target = new List<TPendingItem>();
            target.AddRange(moved.Select(remap));
        }
    }

    public int PendingCount
    {
        get { lock (_sync) return _pendingSaved.Values.Sum(l => l.Count) + _pendingNew.Values.Sum(l => l.Count); }
    }

    /// <summary>Flat copy of every queued item (saved rows first, then new rows).</summary>
    public List<TPendingItem> SnapshotAll()
    {
        lock (_sync) return _pendingSaved.Values.SelectMany(l => l).Concat(_pendingNew.Values.SelectMany(l => l)).ToList();
    }

    public bool HasAnyPending => PendingCount > 0;

    /// <summary>Copies the saved-row queue (key + item copies) without removing anything.</summary>
    public List<KeyValuePair<TServerKey, List<TPendingItem>>> SnapshotSaved()
    {
        lock (_sync) return _pendingSaved.Select(kv => new KeyValuePair<TServerKey, List<TPendingItem>>(kv.Key, kv.Value.ToList())).ToList();
    }
}
