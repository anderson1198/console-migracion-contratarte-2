using System;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Collections.Generic;
using Dapper;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Migracion.Model;

var config = new ConfigurationBuilder()
    .SetBasePath(Directory.GetCurrentDirectory())
    .AddJsonFile("appsettings.json", optional: false, reloadOnChange: true)
    .AddJsonFile($"appsettings.{Environment.GetEnvironmentVariable("DOTNET_ENVIRONMENT")}.json", optional: true)
    .AddEnvironmentVariables()
    .Build();

var tenantId = config["Graph:TenantId"] ?? throw new Exception("Falta Graph:TenantId");
var clientId = config["Graph:ClientId"] ?? throw new Exception("Falta Graph:ClientId");
var clientSecret = config["Graph:ClientSecret"] ?? throw new Exception("Falta Graph:ClientSecret");
var spHost = config["Graph:SharePointHost"] ?? throw new Exception("Falta Graph:SharePointHost");
var sitePath = config["Graph:SitePath"];
if (string.IsNullOrWhiteSpace(sitePath))
    throw new Exception("Falta Graph:SitePath");
var libraryBase = (config["Graph:LibraryBase"] ?? "").Trim().Trim('/');
if (string.IsNullOrEmpty(libraryBase))
    throw new Exception("Falta Graph:LibraryBase");
const string ContraparteIncorrecta = "d8df3969-d7c3-40c3-903c-d013653cba76";

var cs = config.GetConnectionString("Default");
using var conn = new SqlConnection(cs);
var resultados = new List<MigracionResultado>();

// Traer registros que apuntan a la carpeta equivocada (tu consulta original)
var sql = "select top 200 S.solicitudId AS SolicitudId, S.ContraparteContractualID, SA.ArchivoURL from SolicitudArchivos AS SA " +
    "left join Solicitud AS S ON S.solicitudId = SA.solicitudId " +
    "where ContraparteContractualID != @ContraparteIncorrecta " +
    "and SA.ArchivoURL like '%' + @ContraparteIncorrecta + '%'  ";
var clientes = (await conn.QueryAsync<SolicitudArchivoMigrate>(sql, new { ContraparteIncorrecta })).ToList();

async Task<string> GetAccessTokenAsync()
{
    var restUrl = $"https://accounts.accesscontrol.windows.net/{tenantId}/tokens/oauth/2";
    using var httpClient = new HttpClient();
    httpClient.DefaultRequestHeaders.Accept.Clear();
var payload = new Dictionary<string, string>
{
    { "Grant_type", "client_credentials" },
    { "client_id", $"{clientId}@{tenantId}" },
    { "client_secret", clientSecret },
    { "resource", $"00000003-0000-0ff1-ce00-000000000000/{spHost}@{tenantId}" }
};
var content = new FormUrlEncodedContent(payload);
var httpResponse = await httpClient.PostAsync(restUrl, content);
    httpResponse.EnsureSuccessStatusCode();
    var json = await httpResponse.Content.ReadAsStringAsync();
    using var doc = JsonDocument.Parse(json);
    if (doc.RootElement.TryGetProperty("access_token", out var tokenEl))
        return tokenEl.GetString() ?? throw new Exception("Token vacio en respuesta ACS");
    throw new Exception("No se encontro access_token en respuesta ACS");
}

string token = await GetAccessTokenAsync();
var siteSegment = sitePath.Trim('/');
var apiRoot = string.IsNullOrEmpty(siteSegment)
    ? $"https://{spHost}/_api/"
    : $"https://{spHost}/{siteSegment}/_api/";
var apiBase = apiRoot + "web/";
using var spClient = new HttpClient { BaseAddress = new Uri(apiBase) };
spClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
var acceptHeader = new MediaTypeWithQualityHeaderValue("application/json");
acceptHeader.Parameters.Add(new NameValueHeaderValue("odata", "verbose"));
spClient.DefaultRequestHeaders.Accept.Add(acceptHeader);

async Task<HttpResponseMessage> SendWithRetryAsync(Func<HttpRequestMessage> requestFactory)
{
    for (int attempt = 0; attempt < 2; attempt++)
    {
        using var req = requestFactory();
        var resp = await spClient.SendAsync(req);
        if (resp.StatusCode == HttpStatusCode.Unauthorized && attempt == 0)
        {
            // refrescar token y reintentar una vez
            token = await GetAccessTokenAsync();
            spClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
            continue;
        }
        return resp;
    }

    // no debería llegar aquí
    return new HttpResponseMessage(HttpStatusCode.Unauthorized);
}

string? ExtractQueryParam(string url, string param)
{
    try
    {
        var u = new Uri(url);
        var q = u.Query.TrimStart('?');
        if (string.IsNullOrEmpty(q)) return null;
        var pairs = q.Split('&', StringSplitOptions.RemoveEmptyEntries);
        foreach (var p in pairs)
        {
            var kv = p.Split('=', 2);
            if (kv.Length == 2 && Uri.UnescapeDataString(kv[0]).Equals(param, StringComparison.OrdinalIgnoreCase))
                return Uri.UnescapeDataString(kv[1]);
        }
    }
    catch { }
    return null;
}

// Normaliza ArchivoURL a ruta relativa dentro del drive (ej.: "Recursos/Solicitudes/...." o "Recursos/.../archivo.ext")
string NormalizeItemPath(string archivoUrl)
{
    if (string.IsNullOrWhiteSpace(archivoUrl)) return archivoUrl ?? "";
    var siteSegment = (sitePath ?? "").Trim('/');
    if (siteSegment.Length == 0)
        throw new Exception("Graph:SitePath vacio; no se puede normalizar rutas");

    // Si viene como AllItems.aspx?id=... o Doc.aspx?sourcedoc=..., extraer la ruta real
    var extractedId = ExtractQueryParam(archivoUrl, "id");
    if (!string.IsNullOrEmpty(extractedId))
    {
        var idx = extractedId.IndexOf("/" + siteSegment + "/", StringComparison.OrdinalIgnoreCase);
        if (idx >= 0)
            return extractedId.Substring(idx + siteSegment.Length + 2).TrimStart('/');
        return extractedId.TrimStart('/');
    }

    var sourcedoc = ExtractQueryParam(archivoUrl, "sourcedoc");
    if (!string.IsNullOrEmpty(sourcedoc))
    {
        var decoded = Uri.UnescapeDataString(sourcedoc).TrimStart('/');
        if (decoded.StartsWith(siteSegment + "/", StringComparison.OrdinalIgnoreCase))
            return decoded.Substring(siteSegment.Length + 1);
        return decoded;
    }

    try
    {
        if (archivoUrl.StartsWith("http", StringComparison.OrdinalIgnoreCase))
        {
            var u = new Uri(archivoUrl);
            var path = Uri.UnescapeDataString(u.AbsolutePath);
            var idx = path.IndexOf("/" + siteSegment + "/", StringComparison.OrdinalIgnoreCase);
            if (idx >= 0)
                return path.Substring(idx + siteSegment.Length + 2).TrimStart('/');
            return path.TrimStart('/');
        }
    }
    catch { /* ignore */ }

    var a = archivoUrl.TrimStart('/');
    if (a.StartsWith(sitePath.TrimStart('/'), StringComparison.OrdinalIgnoreCase))
        return a.Substring(sitePath.TrimStart('/').Length).TrimStart('/');
    return a;
}

string ToServerRelative(string pathRelativeToSite)
{
    var site = sitePath.StartsWith('/') ? sitePath : "/" + sitePath;
    var trimmed = pathRelativeToSite.Trim('/');
    return $"{site.TrimEnd('/')}/{trimmed}";
}

string NormalizeServerRelative(string path)
{
    if (string.IsNullOrWhiteSpace(path)) return "";
    var p = path.Trim();
    if (p.StartsWith("http", StringComparison.OrdinalIgnoreCase))
    {
        var u = new Uri(p);
        return u.AbsolutePath;
    }

    // si ya viene con /sites/PruebaDocumentos/... la dejamos
    var site = sitePath.StartsWith('/') ? sitePath : "/" + sitePath;
    if (p.StartsWith(site, StringComparison.OrdinalIgnoreCase))
        return p;

    // si viene sin slash inicial, convertirla a server-relative del sitio
    if (!p.StartsWith("/"))
        return ToServerRelative(p);

    return p;
}

string ToAbsoluteUrl(string serverRelative)
{
    var srv = NormalizeServerRelative(serverRelative);
    return $"https://{spHost}{srv}";
}

// Convierte una ruta server-relative completa (/sites/Prueba/.../archivo) en la ruta que se guarda en DB (/Recursos/.../archivo)
string ToDbPath(string serverRelative)
{
    var normalized = NormalizeServerRelative(serverRelative);
    var site = sitePath.StartsWith('/') ? sitePath : "/" + sitePath;
    if (normalized.StartsWith(site, StringComparison.OrdinalIgnoreCase))
        return normalized.Substring(site.Length);
    return normalized;
}

async Task<bool> FolderExistsAsync(string serverRelative)
{
    var normalized = NormalizeServerRelative(serverRelative);
    var resp = await SendWithRetryAsync(() =>
        new HttpRequestMessage(HttpMethod.Get, $"GetFolderByServerRelativePath(decodedurl='{normalized}')"));
    return resp.IsSuccessStatusCode;
}

async Task<bool> FileExistsAsync(string serverRelative)
{
    var normalized = NormalizeServerRelative(serverRelative);
    var resp = await SendWithRetryAsync(() =>
        new HttpRequestMessage(HttpMethod.Get, $"GetFileByServerRelativePath(decodedurl='{normalized}')?$select=Name"));
    return resp.IsSuccessStatusCode;
}

async Task<List<(string name, string serverRelative)>> ListFilesInFolderAsync(string serverRelativeFolder)
{
    var normalized = NormalizeServerRelative(serverRelativeFolder);
    var resp = await SendWithRetryAsync(() =>
        new HttpRequestMessage(HttpMethod.Get, $"GetFolderByServerRelativePath(decodedurl='{normalized}')/Files?$select=Name,ServerRelativeUrl"));
    var list = new List<(string, string)>();
    var body = await resp.Content.ReadAsStringAsync();
    if (!resp.IsSuccessStatusCode)
    {
        Console.Error.WriteLine($"List files failed {(int)resp.StatusCode}: {body}");
        return list;
    }
    using var doc = JsonDocument.Parse(body);
    if (doc.RootElement.TryGetProperty("d", out var d) && d.TryGetProperty("results", out var results))
    {
        foreach (var f in results.EnumerateArray())
        {
            var name = f.GetProperty("Name").GetString() ?? "unknown";
            var srv = f.GetProperty("ServerRelativeUrl").GetString() ?? "";
            list.Add((name, srv));
        }
    }
    return list;
}

async Task<bool> EnsureFolderPathExistsAsync(string serverRelative)
{
    if (string.IsNullOrWhiteSpace(serverRelative)) return true;
    var normalized = NormalizeServerRelative(serverRelative);
    var targetSegments = normalized.Trim('/').Split('/');
    var siteSegments = sitePath.Trim('/').Split('/', StringSplitOptions.RemoveEmptyEntries);

    // arranca desde el sitio (ya existe) y solo crea desde la parte variable en adelante
    var startIndex = siteSegments.Length;
    var current = "/" + string.Join("/", siteSegments);
    for (int i = startIndex; i < targetSegments.Length; i++)
    {
        var seg = targetSegments[i];
        current = string.IsNullOrEmpty(current) ? "/" + seg : $"{current}/{seg}";
        if (await FolderExistsAsync(current)) continue;

        var payload = new
        {
            __metadata = new { type = "SP.Folder" },
            ServerRelativeUrl = current
        };
        var resp = await SendWithRetryAsync(() =>
        {
            var json = JsonSerializer.Serialize(payload);
            var content = new StringContent(json, Encoding.UTF8, "application/json");
            content.Headers.ContentType!.Parameters.Add(new NameValueHeaderValue("odata", "verbose"));
            return new HttpRequestMessage(HttpMethod.Post, "folders") { Content = content };
        });
        if (!resp.IsSuccessStatusCode)
        {
            var body = await resp.Content.ReadAsStringAsync();
            Console.Error.WriteLine($"Create folder '{current}' failed {(int)resp.StatusCode}: {body}");
            return false;
        }
    }
    return true;
}

async Task<bool> MoveFileAsync(string sourceServerRelative, string destServerRelative)
{
    var src = NormalizeServerRelative(sourceServerRelative);
    var dest = NormalizeServerRelative(destServerRelative);

    // Usa MoveCopyUtil.MoveFileByPath para evitar URLs largas en la query.
    var resp = await SendWithRetryAsync(() =>
    {
        var payload = new
        {
            srcPath = new
            {
                __metadata = new { type = "SP.ResourcePath" },
                DecodedUrl = ToAbsoluteUrl(src)
            },
            destPath = new
            {
                __metadata = new { type = "SP.ResourcePath" },
                DecodedUrl = ToAbsoluteUrl(dest)
            },
            options = new
            {
                __metadata = new { type = "SP.MoveCopyOptions" },
                ResetAuthorAndCreatedOnCopy = false,
                KeepBoth = false,
                ShouldBypassSharedLocks = true
            }
        };
        var json = JsonSerializer.Serialize(payload);
        var content = new StringContent(json, Encoding.UTF8, "application/json");
        content.Headers.ContentType!.Parameters.Add(new NameValueHeaderValue("odata", "verbose"));
        var moveUrl = $"{apiRoot}SP.MoveCopyUtil.MoveFileByPath()";
        return new HttpRequestMessage(HttpMethod.Post, moveUrl) { Content = content };
    });

    if (resp.IsSuccessStatusCode) return true;
    var body = await resp.Content.ReadAsStringAsync();
    Console.Error.WriteLine($"Move failed {(int)resp.StatusCode}: {body}");
    return false;
}

string BuildDestinationFolderPath(SolicitudArchivoMigrate reg)
{
    // Estructura: {libraryBase}/{contraparte}/{solicitudId}
    return $"{libraryBase}/{reg.ContraparteContractualID}/{reg.SolicitudId}";
}

// --- flujo principal ---
Console.WriteLine($"Usando host {spHost}, sitio {sitePath} y libreria base {libraryBase}");

foreach (var reg in clientes)
{
    try
    {
        Console.WriteLine($"Procesando SolicitudId={reg.SolicitudId}, Contraparte={reg.ContraparteContractualID}");
        var raw = reg.ArchivoURL ?? "";
        if (string.IsNullOrWhiteSpace(raw))
        {
            Console.Error.WriteLine("ArchivoURL vacio en DB. Saltando registro.");
            resultados.Add(new MigracionResultado
            {
                SolicitudId = reg.SolicitudId,
                RutaAnterior = raw,
                RutaNueva = "",
                SeMigroArchivo = false,
                SeActualizoBD = false,
                MsgError = "ArchivoURL vacio en DB"
            });
            continue;
        }

        var relative = NormalizeItemPath(raw);
        Console.WriteLine("Relative path detected: " + relative);
        var serverRelative = ToServerRelative(relative);

        var isFile = await FileExistsAsync(serverRelative);
        var isFolder = isFile ? false : await FolderExistsAsync(serverRelative);
        if (!isFile && !isFolder)
        {
            Console.Error.WriteLine("Item no encontrado por la ruta. Saltando registro.");
            resultados.Add(new MigracionResultado
            {
                SolicitudId = reg.SolicitudId,
                RutaAnterior = raw,
                RutaNueva = "",
                SeMigroArchivo = false,
                SeActualizoBD = false,
                MsgError = "Item no encontrado en SharePoint"
            });
            continue;
        }

        var destinoFolderPath = BuildDestinationFolderPath(reg);
        var destinoFolderServer = ToServerRelative(destinoFolderPath);
        var destinoOk = await EnsureFolderPathExistsAsync(destinoFolderServer);
        if (!destinoOk)
        {
            Console.Error.WriteLine("No se pudo crear/obtener carpeta destino. Saltando registro.");
            resultados.Add(new MigracionResultado
            {
                SolicitudId = reg.SolicitudId,
                RutaAnterior = raw,
                RutaNueva = "",
                SeMigroArchivo = false,
                SeActualizoBD = false,
                MsgError = "No se pudo crear/obtener carpeta destino"
            });
            continue;
        }

        // carpeta origen: mover todos los archivos dentro
        if (isFolder)
        {
            var children = await ListFilesInFolderAsync(serverRelative);
            if (children.Count == 0)
            {
                Console.WriteLine("Carpeta vacia. Saltando.");
                continue;
            }

            foreach (var child in children)
            {
                var childName = child.name;

                var destFileServer = $"{destinoFolderServer.TrimEnd('/')}/{childName}";
                var moved = await MoveFileAsync(child.serverRelative, destFileServer);
                if (!moved)
                {
                    Console.Error.WriteLine("Fallo moviendo child: " + childName);
                    resultados.Add(new MigracionResultado
                    {
                        SolicitudId = reg.SolicitudId,
                        RutaAnterior = child.serverRelative,
                        RutaNueva = "",
                        SeMigroArchivo = false,
                        SeActualizoBD = false,
                        MsgError = "Fallo moviendo child"
                    });
                    continue;
                }
                var newWebUrl = ToDbPath(destFileServer);

                // Actualizar registros en DB: intentar actualizar cualquier fila que coincida con el nombre del archivo y solicitud
                var updateSql = "UPDATE SolicitudArchivos SET ArchivoURL = @NewArchivoURL WHERE solicitudId = @SolicitudId AND ArchivoURL LIKE @MatchPattern";
                var matchPattern = $"%{childName}%"; // heuristica: actualizar filas que contienen el nombre de archivo
                var updated = await conn.ExecuteAsync(updateSql, new { NewArchivoURL = newWebUrl, SolicitudId = reg.SolicitudId, MatchPattern = matchPattern });
                Console.WriteLine($"Actualizados {updated} filas para archivo {childName}");
                resultados.Add(new MigracionResultado
                {
                    SolicitudId = reg.SolicitudId,
                    RutaAnterior = child.serverRelative,
                    RutaNueva = newWebUrl,
                    SeMigroArchivo = true,
                    SeActualizoBD = updated > 0,
                    MsgError = updated > 0 ? "" : "Sin filas actualizadas en BD"
                });
            }

            continue;
        }

        // si es archivo: moverlo y actualizar la fila correspondiente
        var fileName = Path.GetFileName(relative);
        var destFilePath = $"{destinoFolderServer.TrimEnd('/')}/{fileName}";
            var movedOk = await MoveFileAsync(serverRelative, destFilePath);
        if (!movedOk)
        {
            Console.Error.WriteLine("No se pudo mover el item.");
            resultados.Add(new MigracionResultado
            {
                SolicitudId = reg.SolicitudId,
                RutaAnterior = raw,
                RutaNueva = "",
                SeMigroArchivo = false,
                SeActualizoBD = false,
                MsgError = "No se pudo mover el item"
            });
            continue;
        }
        var movedWebUrl = ToDbPath(destFilePath);

        // Actualizar la fila concreta (coincidiendo por solicitudId y la URL antigua)
        var q = "UPDATE SolicitudArchivos SET ArchivoURL = @NewArchivoURL WHERE solicitudId = @SolicitudId AND ArchivoURL = @OldArchivoURL";
        var affected = await conn.ExecuteAsync(q, new { NewArchivoURL = movedWebUrl, SolicitudId = reg.SolicitudId, OldArchivoURL = reg.ArchivoURL });
        Console.WriteLine($"Registros actualizados: {affected} (SolicitudId={reg.SolicitudId})");
        resultados.Add(new MigracionResultado
        {
            SolicitudId = reg.SolicitudId,
            RutaAnterior = raw,
            RutaNueva = movedWebUrl,
            SeMigroArchivo = true,
            SeActualizoBD = affected > 0,
            MsgError = affected > 0 ? "" : "Sin filas actualizadas en BD"
        });
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine("Error procesando registro: " + ex.Message);
        resultados.Add(new MigracionResultado
        {
            SolicitudId = reg.SolicitudId,
            RutaAnterior = reg.ArchivoURL,
            RutaNueva = "",
            SeMigroArchivo = false,
            SeActualizoBD = false,
            MsgError = ex.Message
        });
    }
}

Console.WriteLine("Proceso finalizado.");
var resumen = new { SolicitudesMigradas = resultados };
var jsonResumen = JsonSerializer.Serialize(resumen, new JsonSerializerOptions { WriteIndented = true });
Console.WriteLine("Resumen JSON:");
Console.WriteLine(jsonResumen);

static class HttpClientExtensions
{
    public static Task<HttpResponseMessage> PatchAsync(this HttpClient client, string requestUri, HttpContent content)
    {
        var request = new HttpRequestMessage(new HttpMethod("PATCH"), requestUri) { Content = content };
        return client.SendAsync(request);
    }
}

class MigracionResultado
{
    public string? SolicitudId { get; set; }
    public string? RutaAnterior { get; set; }
    public string? RutaNueva { get; set; }
    public bool SeMigroArchivo { get; set; }
    public bool SeActualizoBD { get; set; }
    public string? MsgError { get; set; }
}
