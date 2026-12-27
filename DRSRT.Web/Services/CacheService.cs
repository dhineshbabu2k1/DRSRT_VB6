using System;
using System.Collections.Generic;
using System.Runtime.Caching;

namespace DRSRT.Web.Services
{
    public static class CacheService
    {
        private static readonly MemoryCache Cache = MemoryCache.Default;
        private static readonly object SyncLock = new object();

        public static T Get<T>(string key)
        {
            if (string.IsNullOrWhiteSpace(key))
            {
                return default(T);
            }

            object val = Cache.Get(key);
            return val is T ? (T)val : default(T);
        }

        public static void Set<T>(string key, T value, int ttlSeconds = 30)
        {
            if (string.IsNullOrWhiteSpace(key) || value == null)
            {
                return;
            }

            var policy = new CacheItemPolicy
            {
                AbsoluteExpiration = DateTimeOffset.UtcNow.AddSeconds(Math.Max(1, ttlSeconds))
            };
            Cache.Set(key, value, policy);
        }

        public static T GetOrAdd<T>(string key, Func<T> factory, int ttlSeconds = 30)
        {
            object existing = Cache.Get(key);
            if (existing is T)
            {
                return (T)existing;
            }

            lock (SyncLock)
            {
                existing = Cache.Get(key);
                if (existing is T)
                {
                    return (T)existing;
                }

                T created = factory();
                if (created != null)
                {
                    Set(key, created, ttlSeconds);
                }
                return created;
            }
        }

        public static void Remove(string key)
        {
            if (!string.IsNullOrWhiteSpace(key))
            {
                Cache.Remove(key);
            }
        }

        public static void RemoveByPrefix(string prefix)
        {
            if (string.IsNullOrWhiteSpace(prefix))
            {
                return;
            }

            var keysToRemove = new List<string>();
            foreach (var item in Cache)
            {
                if (item.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    keysToRemove.Add(item.Key);
                }
            }

            for (int i = 0; i < keysToRemove.Count; i++)
            {
                Cache.Remove(keysToRemove[i]);
            }
        }
    }
}
