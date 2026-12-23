using System.Net;
using System.Net.Http;
using System.Reflection;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace CekRekapBank.Services;

public sealed record UpdateCheckResult(
    bool Success,
    bool UpdateAvailable,
    string CurrentVersion,
    string LatestVersion,
    string ReleasePageUrl,
    string? DirectDownloadUrl,
    string ReleaseNotes,
    string? ErrorMessage);

public static class UpdateChecker
{
    public const string RepoOwner = "opqdul";
    public const string RepoName = "cek-rekap-bank";
    public static readonly string LatestReleaseApiUrl = $"https://api.github.com/repos/{RepoOwner}/{RepoName}/releases/latest";
    public static readonly string ReleasesPageUrl = $"https://github.com/{RepoOwner}/{RepoName}/releases";

    private static readonly HttpClient Client = CreateHttpClient();

    public static Version CurrentVersionObj
    {
        get
        {
            var v = Assembly.GetExecutingAssembly().GetName().Version;
            if (v == null) return new Version(0, 0, 2);
            return new Version(v.Major, v.Minor, Math.Max(0, v.Build));
        }
    }

    public static string CurrentVersionDisplay => $"v{CurrentVersionObj.Major}.{CurrentVersionObj.Minor}.{CurrentVersionObj.Build}";

    private static HttpClient CreateHttpClient()
    {
        var client = new HttpClient
        {
            Timeout = TimeSpan.FromSeconds(8)
        };
        client.DefaultRequestHeaders.UserAgent.ParseAdd($"CekRekapBank/{CurrentVersionDisplay}");
        client.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
        return client;
    }

    public static async Task<UpdateCheckResult> CheckLatestReleaseAsync(CancellationToken ct = default)
    {
        string current = CurrentVersionDisplay;
        try
        {
            using var response = await Client.GetAsync(LatestReleaseApiUrl, ct).ConfigureAwait(false);
            if (response.StatusCode == HttpStatusCode.NotFound)
            {
                return new UpdateCheckResult(
                    Success: true,
                    UpdateAvailable: false,
                    CurrentVersion: current,
                    LatestVersion: current,
                    ReleasePageUrl: ReleasesPageUrl,
                    DirectDownloadUrl: null,
                    ReleaseNotes: string.Empty,
                    ErrorMessage: null);
            }

            if (!response.IsSuccessStatusCode)
            {
                return new UpdateCheckResult(
                    Success: false,
                    UpdateAvailable: false,
                    CurrentVersion: current,
                    LatestVersion: current,
                    ReleasePageUrl: ReleasesPageUrl,
                    DirectDownloadUrl: null,
                    ReleaseNotes: string.Empty,
                    ErrorMessage: $"HTTP {(int)response.StatusCode}");
            }

            string json = await response.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;

            string tag = root.TryGetProperty("tag_name", out var tagProp) ? (tagProp.GetString() ?? string.Empty).Trim() : string.Empty;
            string htmlUrl = root.TryGetProperty("html_url", out var urlProp) ? (urlProp.GetString() ?? ReleasesPageUrl) : ReleasesPageUrl;
            string body = root.TryGetProperty("body", out var bodyProp) ? (bodyProp.GetString() ?? string.Empty).Trim() : string.Empty;

            string? exeUrl = null;
            if (root.TryGetProperty("assets", out var assetsProp) && assetsProp.ValueKind == JsonValueKind.Array)
            {
                foreach (var asset in assetsProp.EnumerateArray())
                {
                    string name = asset.TryGetProperty("name", out var nProp) ? (nProp.GetString() ?? string.Empty) : string.Empty;
                    if (name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase) &&
                        asset.TryGetProperty("browser_download_url", out var dlProp))
                    {
                        exeUrl = dlProp.GetString();
                        break;
                    }
                }
            }

            if (!TryParseThreePartVersion(tag, out var latestObj))
            {
                return new UpdateCheckResult(
                    Success: true,
                    UpdateAvailable: false,
                    CurrentVersion: current,
                    LatestVersion: string.IsNullOrEmpty(tag) ? current : tag,
                    ReleasePageUrl: htmlUrl,
                    DirectDownloadUrl: exeUrl,
                    ReleaseNotes: body,
                    ErrorMessage: null);
            }

            string latestDisplay = $"v{latestObj.Major}.{latestObj.Minor}.{latestObj.Build}";
            bool hasNewer = latestObj > CurrentVersionObj;

            return new UpdateCheckResult(
                Success: true,
                UpdateAvailable: hasNewer,
                CurrentVersion: current,
                LatestVersion: latestDisplay,
                ReleasePageUrl: htmlUrl,
                DirectDownloadUrl: exeUrl,
                ReleaseNotes: body,
                ErrorMessage: null);
        }
        catch (Exception ex)
        {
            return new UpdateCheckResult(
                Success: false,
                UpdateAvailable: false,
                CurrentVersion: current,
                LatestVersion: current,
                ReleasePageUrl: ReleasesPageUrl,
                DirectDownloadUrl: null,
                ReleaseNotes: string.Empty,
                ErrorMessage: ex.Message);
        }
    }

    private static bool TryParseThreePartVersion(string raw, out Version parsed)
    {
        var m = Regex.Match(raw ?? string.Empty, @"(\d+)\.(\d+)(?:\.(\d+))?");
        if (m.Success &&
            int.TryParse(m.Groups[1].Value, out int maj) &&
            int.TryParse(m.Groups[2].Value, out int min))
        {
            int patch = m.Groups[3].Success && int.TryParse(m.Groups[3].Value, out int p) ? p : 0;
            parsed = new Version(maj, min, patch);
            return true;
        }
        parsed = new Version(0, 0, 0);
        return false;
    }
}
