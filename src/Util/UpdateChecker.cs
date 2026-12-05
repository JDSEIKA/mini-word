using System;
using System.Net;
using System.Text.RegularExpressions;
using System.Threading;

namespace WordPadClone.Util
{
    internal sealed class UpdateInfo
    {
        public string Tag = string.Empty;
        public string Url = string.Empty;
    }

    internal static class UpdateChecker
    {
        private const string ReleasesUrl =
            "https://api.github.com/repos/JDSEIKA/mini-word/releases?per_page=1";

        public static void CheckAsync(Action<UpdateInfo> completed, Action<Exception> failed)
        {
            ThreadPool.QueueUserWorkItem(delegate
            {
                try
                {
                    ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072;
                    HttpWebRequest request = (HttpWebRequest)WebRequest.Create(ReleasesUrl);
                    request.UserAgent = "MiniWord/" + AppInfo.VersionTag;
                    request.Accept = "application/vnd.github+json";
                    request.Timeout = 8000;
                    request.ReadWriteTimeout = 8000;
                    request.AllowAutoRedirect = false;
                    using (WebResponse response = request.GetResponse())
                    using (System.IO.Stream stream = response.GetResponseStream())
                    using (System.IO.StreamReader reader = new System.IO.StreamReader(stream))
                    {
                        string json = reader.ReadToEnd();
                        Match tag = Regex.Match(json, "\"tag_name\"\\s*:\\s*\"([^\"]+)\"");
                        Match url = Regex.Match(json, "\"html_url\"\\s*:\\s*\"([^\"]+)\"");
                        if (!tag.Success || !url.Success)
                            throw new InvalidOperationException("Respuesta de actualización incompleta.");
                        UpdateInfo info = new UpdateInfo();
                        info.Tag = tag.Groups[1].Value;
                        info.Url = url.Groups[1].Value.Replace("\\/", "/");
                        Uri uri;
                        if (!Uri.TryCreate(info.Url, UriKind.Absolute, out uri)
                            || uri.Scheme != Uri.UriSchemeHttps
                            || !string.Equals(uri.Host, "github.com", StringComparison.OrdinalIgnoreCase))
                            throw new InvalidOperationException("URL de actualización no permitida.");
                        if (completed != null) completed(info);
                    }
                }
                catch (Exception ex)
                {
                    if (failed != null) failed(ex);
                }
            });
        }

        public static bool IsNewer(string currentTag, string candidateTag)
        {
            int[] current = ParseVersion(currentTag);
            int[] candidate = ParseVersion(candidateTag);
            if (current == null || candidate == null) return false;
            for (int i = 0; i < 3; i++)
            {
                if (candidate[i] > current[i]) return true;
                if (candidate[i] < current[i]) return false;
            }
            return false;
        }

        private static int[] ParseVersion(string tag)
        {
            Match match = Regex.Match(tag ?? string.Empty, "(\\d+)\\.(\\d+)\\.(\\d+)");
            if (!match.Success) return null;
            return new int[]
            {
                int.Parse(match.Groups[1].Value),
                int.Parse(match.Groups[2].Value),
                int.Parse(match.Groups[3].Value)
            };
        }
    }
}
