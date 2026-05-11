using Azure.Storage.Blobs;
using Azure.Storage.Blobs.Models;

namespace TeamXP_API.Services
{
    public class BlobStorageService
    {
        private readonly BlobServiceClient _blobServiceClient;
        private const string ContainerName = "imagenes-usuarios";

        public BlobStorageService(IConfiguration configuration)
        {
            var connectionString = configuration["BlobStorage"]
                ?? throw new InvalidOperationException("Falta el secret 'BlobStorage' en Key Vault.");
            _blobServiceClient = new BlobServiceClient(connectionString);
        }

        /// <summary>
        /// Sube un archivo al container y devuelve la URL pública del blob.
        /// </summary>
        public async Task<string> SubirArchivoAsync(Stream contenido, string blobPath, string contentType)
        {
            var containerClient = _blobServiceClient.GetBlobContainerClient(ContainerName);
            await containerClient.CreateIfNotExistsAsync(PublicAccessType.Blob);

            var blobClient = containerClient.GetBlobClient(blobPath);
            await blobClient.UploadAsync(contenido, new BlobHttpHeaders { ContentType = contentType });

            return blobClient.Uri.ToString();
        }

        /// <summary>
        /// Elimina un blob dado su URL completa (tal como se guardó en RutaServidor).
        /// </summary>
        public async Task EliminarArchivoAsync(string blobUrl)
        {
            if (!Uri.TryCreate(blobUrl, UriKind.Absolute, out var uri))
                return;

            // La ruta del blob dentro del container es todo lo que va después de "/{containerName}/"
            var segments = uri.AbsolutePath.Split('/', 3);
            if (segments.Length < 3)
                return;

            var blobPath = segments[2];
            var containerClient = _blobServiceClient.GetBlobContainerClient(ContainerName);
            await containerClient.GetBlobClient(blobPath).DeleteIfExistsAsync();
        }
    }
}
