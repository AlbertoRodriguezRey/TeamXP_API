using Microsoft.AspNetCore.DataProtection;
using Microsoft.Extensions.Caching.Distributed;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace TeamXP_API.Extensions
{
    public static class DistributedCacheExtensions
    {
        private static readonly JsonSerializerOptions JsonOptions = new()
        {
            ReferenceHandler = ReferenceHandler.IgnoreCycles
        };

        public static async Task SetObjectAsync<T>(
            this IDistributedCache cache,
            IDataProtector protector,
            string key,
            T value,
            DistributedCacheEntryOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            if (string.IsNullOrEmpty(key))
                throw new ArgumentNullException(nameof(key));

            ArgumentNullException.ThrowIfNull(protector);

            var json = JsonSerializer.Serialize(value, JsonOptions);
            var plainBytes = Encoding.UTF8.GetBytes(json);
            var protectedBytes = protector.Protect(plainBytes);

            await cache.SetAsync(key, protectedBytes, options ?? new DistributedCacheEntryOptions
            {
                AbsoluteExpirationRelativeToNow = TimeSpan.FromMinutes(30),
                SlidingExpiration = TimeSpan.FromMinutes(10)
            }, cancellationToken);
        }

        public static async Task<T?> GetObjectAsync<T>(
            this IDistributedCache cache,
            IDataProtector protector,
            string key,
            CancellationToken cancellationToken = default)
        {
            if (string.IsNullOrEmpty(key))
                throw new ArgumentNullException(nameof(key));

            ArgumentNullException.ThrowIfNull(protector);

            var protectedBytes = await cache.GetAsync(key, cancellationToken);

            if (protectedBytes == null || protectedBytes.Length == 0)
                return default;

            try
            {
                var plainBytes = protector.Unprotect(protectedBytes);
                var json = Encoding.UTF8.GetString(plainBytes);
                return JsonSerializer.Deserialize<T>(json, JsonOptions);
            }
            catch (Exception)
            {
                await cache.RemoveAsync(key, cancellationToken);
                return default;
            }
        }

        public static void SetObject<T>(
            this IDistributedCache cache,
            IDataProtector protector,
            string key,
            T value,
            DistributedCacheEntryOptions? options = null)
        {
            if (string.IsNullOrEmpty(key))
                throw new ArgumentNullException(nameof(key));

            ArgumentNullException.ThrowIfNull(protector);

            var json = JsonSerializer.Serialize(value, JsonOptions);
            var plainBytes = Encoding.UTF8.GetBytes(json);
            var protectedBytes = protector.Protect(plainBytes);

            cache.Set(key, protectedBytes, options ?? new DistributedCacheEntryOptions
            {
                AbsoluteExpirationRelativeToNow = TimeSpan.FromMinutes(30),
                SlidingExpiration = TimeSpan.FromMinutes(10)
            });
        }

        public static T? GetObject<T>(
            this IDistributedCache cache,
            IDataProtector protector,
            string key)
        {
            if (string.IsNullOrEmpty(key))
                throw new ArgumentNullException(nameof(key));

            ArgumentNullException.ThrowIfNull(protector);

            var protectedBytes = cache.Get(key);

            if (protectedBytes == null || protectedBytes.Length == 0)
                return default;

            try
            {
                var plainBytes = protector.Unprotect(protectedBytes);
                var json = Encoding.UTF8.GetString(plainBytes);
                return JsonSerializer.Deserialize<T>(json, JsonOptions);
            }
            catch (Exception)
            {
                cache.Remove(key);
                return default;
            }
        }
    }
}
