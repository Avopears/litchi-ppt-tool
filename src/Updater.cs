using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace PptSelectionExport
{
    /// <summary>The newest release on GitHub, as far as updating needs it.</summary>
    internal sealed class ReleaseInfo
    {
        public Version Version;
        /// <summary>The release's page, with what is new in it.</summary>
        public string PageUrl;
        /// <summary>The installer: its file name, where to download it, its size (0 when not known) and SHA-256 (null when not known).</summary>
        public string AssetName, AssetUrl, Sha256;
        public long Size;
    }

    /// <summary>
    /// Updating from inside PowerPoint: asks GitHub for the newest release, downloads its installer, checks that the file is
    /// whole and the version it says it is, and starts it with /update. The installer then waits for PowerPoint to close
    /// (the add-in's DLL cannot be replaced while it is loaded) and upgrades in place, keeping the settings.
    /// Nothing is sent but the request itself: no identifiers, no statistics.
    /// </summary>
    internal static class Updater
    {
        public const string Repository = "Avopears/litchi-ppt-tool";
        public const string HomePage = "https://github.com/" + Repository;
        private const string LatestApi = "https://api.github.com/repos/" + Repository + "/releases/latest";
        private const string LatestPage = HomePage + "/releases/latest";

        /// <summary>The version of the add-in that is running, e.g. 1.11.1.</summary>
        public static Version Current
        {
            get
            {
                Version v = typeof(Updater).Assembly.GetName().Version;
                return new Version(v.Major, v.Minor, Math.Max(0, v.Build));
            }
        }

        public static string Text(Version v) { return v.ToString(3); }

        /// <summary>True when <paramref name="latest"/> is a later version than <paramref name="current"/> (the fourth part is not used).</summary>
        public static bool IsNewer(Version latest, Version current)
        {
            if (latest == null) return false;
            return new Version(latest.Major, latest.Minor, Math.Max(0, latest.Build)).CompareTo(new Version(current.Major, current.Minor, Math.Max(0, current.Build))) > 0;
        }

        /// <summary>"v1.12.0" or "1.12" to a version; null when the tag is not one.</summary>
        public static Version ParseTag(string tag)
        {
            Match m = Regex.Match(tag ?? "", @"^\s*v?(\d+)\.(\d+)(?:\.(\d+))?\s*$", RegexOptions.IgnoreCase);
            if (!m.Success) return null;
            int major, minor, build = 0;
            if (!int.TryParse(m.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out major) ||
                !int.TryParse(m.Groups[2].Value, NumberStyles.None, CultureInfo.InvariantCulture, out minor) ||
                (m.Groups[3].Success && !int.TryParse(m.Groups[3].Value, NumberStyles.None, CultureInfo.InvariantCulture, out build))) return null;
            return new Version(major, minor, build);
        }

        // ------------------------------------------------------------ asking GitHub

        /// <summary>
        /// The newest release. GitHub's API answers with the installer's size and SHA-256; when it does not answer (it
        /// allows 60 questions an hour from one address, and a campus network can share one address), the release pages
        /// are asked instead: where "latest" leads gives the version, the installer's name follows from it, and the list
        /// of the release's files gives its SHA-256. Throws <see cref="WebException"/> when neither can be reached.
        /// </summary>
        public static ReleaseInfo Latest()
        {
            UseCurrentTls();
            try
            {
                ReleaseInfo r = ParseRelease(Get(LatestApi));
                if (r != null && r.AssetUrl != null) return r;
            }
            catch (WebException) { }
            catch (InvalidOperationException) { }
            catch (ArgumentException) { }
            return FromLatestPage();
        }

        /// <summary>What the API says of a release: its version from the tag, and the one installer among its files.</summary>
        public static ReleaseInfo ParseRelease(string json)
        {
            var root = new JavaScriptSerializer { MaxJsonLength = 16 * 1024 * 1024 }.DeserializeObject(json) as Dictionary<string, object>;
            if (root == null) return null;
            Version v = ParseTag(root.ContainsKey("tag_name") ? root["tag_name"] as string : null);
            if (v == null) return null;
            var r = new ReleaseInfo { Version = v, PageUrl = Str(root, "html_url") ?? LatestPage };
            object[] assets = root.ContainsKey("assets") ? root["assets"] as object[] : null;
            if (assets != null)
                foreach (object o in assets)
                {
                    var a = o as Dictionary<string, object>;
                    string name = a == null ? null : Str(a, "name");
                    if (name == null || !IsInstallerName(name)) continue;
                    string url = Str(a, "browser_download_url");
                    if (!IsOurDownload(url)) continue;
                    r.AssetName = name;
                    r.AssetUrl = url;
                    object size;
                    if (a.TryGetValue("size", out size) && size != null) r.Size = Convert.ToInt64(size, CultureInfo.InvariantCulture);
                    string digest = Str(a, "digest");
                    if (digest != null && digest.StartsWith("sha256:", StringComparison.OrdinalIgnoreCase)) r.Sha256 = digest.Substring(7).ToLowerInvariant();
                    break;
                }
            return r;
        }

        private static string Str(Dictionary<string, object> d, string key)
        {
            object o;
            return d.TryGetValue(key, out o) ? o as string : null;
        }

        /// <summary>Litchi-Setup-1.12.0.exe</summary>
        private static bool IsInstallerName(string name)
        {
            return Regex.IsMatch(name, @"^Litchi-Setup-\d+\.\d+(\.\d+)?\.exe$", RegexOptions.IgnoreCase);
        }

        /// <summary>Only a file of this repository's releases on github.com is ever downloaded.</summary>
        public static bool IsOurDownload(string url)
        {
            return url != null && url.StartsWith(HomePage + "/releases/download/", StringComparison.OrdinalIgnoreCase);
        }

        private static ReleaseInfo FromLatestPage()
        {
            var req = (HttpWebRequest)WebRequest.Create(LatestPage);
            Prepare(req);
            req.Method = "HEAD";
            req.AllowAutoRedirect = false;
            string location;
            using (var resp = (HttpWebResponse)req.GetResponse()) location = resp.Headers[HttpResponseHeader.Location];
            Match m = Regex.Match(location ?? "", @"/releases/tag/([^/?#]+)$");
            Version v = m.Success ? ParseTag(Uri.UnescapeDataString(m.Groups[1].Value)) : null;
            if (v == null) throw new WebException(Strings.T("update.err.answer"));
            string tag = Uri.UnescapeDataString(m.Groups[1].Value), name = "Litchi-Setup-" + Text(v) + ".exe";
            var r = new ReleaseInfo
            {
                Version = v,
                PageUrl = HomePage + "/releases/tag/" + Uri.EscapeDataString(tag),
                AssetName = name,
                AssetUrl = HomePage + "/releases/download/" + Uri.EscapeDataString(tag) + "/" + name,
            };
            try { r.Sha256 = DigestOnPage(Get(HomePage + "/releases/expanded_assets/" + Uri.EscapeDataString(tag), "text/html"), r.AssetUrl); }
            catch (WebException) { }        // then the other checks have to do
            return r;
        }

        /// <summary>
        /// The SHA-256 the release's list of files shows for one of them: each file is an item of the list, with a link to
        /// it and its digest. Null when the list has no digest for it.
        /// </summary>
        public static string DigestOnPage(string html, string assetUrl)
        {
            string link = "href=\"" + assetUrl.Substring("https://github.com".Length) + "\"";
            foreach (string item in Regex.Split(html ?? "", @"<li\b"))
            {
                if (item.IndexOf(link, StringComparison.OrdinalIgnoreCase) < 0) continue;
                Match d = Regex.Match(item, @"sha256:([0-9a-f]{64})\b", RegexOptions.IgnoreCase);
                return d.Success ? d.Groups[1].Value.ToLowerInvariant() : null;
            }
            return null;
        }

        private static string Get(string url, string accept = "application/vnd.github+json")
        {
            var req = (HttpWebRequest)WebRequest.Create(url);
            Prepare(req);
            req.Accept = accept;
            using (var resp = (HttpWebResponse)req.GetResponse())
            using (var r = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                return r.ReadToEnd();
        }

        private static void Prepare(HttpWebRequest req)
        {
            req.UserAgent = "Litchi-PPT-Tool/" + Text(Current);     // GitHub turns away requests without one
            req.Timeout = 15000;
            req.ReadWriteTimeout = 30000;
            req.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;
        }

        /// <summary>GitHub takes TLS 1.2 or later, which .NET 4 in an Office process may not offer unless asked.</summary>
        private static void UseCurrentTls()
        {
            try { ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; } catch (NotSupportedException) { }
        }

        // ------------------------------------------------------------ downloading

        /// <summary>Where downloaded installers wait: %TEMP%\Litchi Update.</summary>
        public static string Folder { get { return Path.Combine(Path.GetTempPath(), "Litchi Update"); } }

        /// <summary>
        /// Downloads the release's installer and checks it: the size and SHA-256 GitHub gave (when it gave them), and that
        /// it is a program whose version is the release's. Returns its path. <paramref name="progress"/> gets the bytes so
        /// far and the total (0 when unknown); <paramref name="cancelled"/> stops it. A file that fails a check is deleted.
        /// </summary>
        public static string Download(ReleaseInfo r, Action<long, long> progress, Func<bool> cancelled)
        {
            if (r == null || !IsOurDownload(r.AssetUrl) || !IsInstallerName(r.AssetName ?? "")) throw new InvalidOperationException(Strings.T("update.err.answer"));
            UseCurrentTls();
            string dir = Folder;
            Directory.CreateDirectory(dir);
            foreach (string old in Directory.GetFiles(dir))         // what an earlier update left behind
                try { File.Delete(old); } catch { }
            string path = Path.Combine(dir, r.AssetName), part = path + ".part";

            var req = (HttpWebRequest)WebRequest.Create(r.AssetUrl);
            Prepare(req);
            req.AutomaticDecompression = DecompressionMethods.None;
            try
            {
                using (var resp = (HttpWebResponse)req.GetResponse())
                {
                    // GitHub hands the file over from its own storage; anything else is not the release's file
                    Uri at = resp.ResponseUri;
                    if (at.Scheme != Uri.UriSchemeHttps) throw new WebException(Strings.T("update.err.answer"));
                    long total = r.Size > 0 ? r.Size : Math.Max(0, resp.ContentLength);
                    using (Stream src = resp.GetResponseStream())
                    using (var dst = new FileStream(part, FileMode.Create, FileAccess.Write))
                    {
                        var buf = new byte[64 * 1024];
                        long done = 0;
                        int n;
                        while ((n = src.Read(buf, 0, buf.Length)) > 0)
                        {
                            if (cancelled != null && cancelled()) throw new OperationCanceledException();
                            dst.Write(buf, 0, n);
                            done += n;
                            if (done > 64L * 1024 * 1024) throw new InvalidDataException(Strings.T("update.err.bad"));     // the installer is half a megabyte
                            if (progress != null) progress(done, total);
                        }
                        // cut off on the way: less than the server said it would send
                        if (resp.ContentLength > 0 && done != resp.ContentLength) throw new InvalidDataException(Strings.T("update.err.bad"));
                    }
                }
                Verify(part, r);
                if (File.Exists(path)) File.Delete(path);
                File.Move(part, path);
            }
            catch
            {
                try { File.Delete(part); } catch { }      // stopped, cut off or not the release's file: nothing half done stays
                throw;
            }
            return path;
        }

        /// <summary>Throws <see cref="InvalidDataException"/> unless the file is the release's installer.</summary>
        public static void Verify(string file, ReleaseInfo r)
        {
            var info = new FileInfo(file);
            if (r.Size > 0 && info.Length != r.Size) throw new InvalidDataException(Strings.T("update.err.bad"));
            if (r.Sha256 != null && !string.Equals(Sha256(file), r.Sha256, StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException(Strings.T("update.err.bad"));
            using (var f = File.OpenRead(file))
                if (f.ReadByte() != 'M' || f.ReadByte() != 'Z') throw new InvalidDataException(Strings.T("update.err.bad"));
            Version v = null;
            try
            {
                FileVersionInfo fv = FileVersionInfo.GetVersionInfo(file);
                v = new Version(fv.FileMajorPart, fv.FileMinorPart, fv.FileBuildPart);
            }
            catch { }
            if (v == null || v.CompareTo(r.Version) != 0) throw new InvalidDataException(Strings.T("update.err.bad"));
        }

        public static string Sha256(string file)
        {
            using (var sha = SHA256.Create())
            using (var f = File.OpenRead(file))
            {
                var sb = new StringBuilder(64);
                foreach (byte b in sha.ComputeHash(f)) sb.Append(b.ToString("x2", CultureInfo.InvariantCulture));
                return sb.ToString();
            }
        }

        /// <summary>Starts the downloaded installer in its update mode: it waits for PowerPoint to close, then upgrades.</summary>
        public static void StartInstaller(string path)
        {
            // PowerPoint may run inside a Windows job that ends its child processes when it ends, which is just when
            // the installer has to go on: start it outside the job where the job allows that
            if (StartOutsideJob(path, "/update")) return;
            var psi = new ProcessStartInfo(path, "/update") { UseShellExecute = true, WorkingDirectory = Path.GetDirectoryName(path) };
            Process.Start(psi);
        }

        /// <summary>True when this process is in a job (or Windows cannot say).</summary>
        public static bool InJob()
        {
            bool inJob;
            try { return !IsProcessInJob(Process.GetCurrentProcess().Handle, IntPtr.Zero, out inJob) || inJob; }
            catch (EntryPointNotFoundException) { return false; }
        }

        private static bool StartOutsideJob(string exe, string args)
        {
            if (!InJob()) return false;
            var si = new STARTUPINFO { cb = Marshal.SizeOf(typeof(STARTUPINFO)) };
            PROCESS_INFORMATION pi;
            var line = new StringBuilder("\"" + exe + "\" " + args);
            const uint CREATE_BREAKAWAY_FROM_JOB = 0x01000000;
            if (!CreateProcess(null, line, IntPtr.Zero, IntPtr.Zero, false, CREATE_BREAKAWAY_FROM_JOB, IntPtr.Zero, Path.GetDirectoryName(exe), ref si, out pi))
                return false;       // the job does not allow it: started the usual way instead
            CloseHandle(pi.hThread);
            CloseHandle(pi.hProcess);
            return true;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct STARTUPINFO
        {
            public int cb;
            public string lpReserved, lpDesktop, lpTitle;
            public int dwX, dwY, dwXSize, dwYSize, dwXCountChars, dwYCountChars, dwFillAttribute, dwFlags;
            public short wShowWindow, cbReserved2;
            public IntPtr lpReserved2, hStdInput, hStdOutput, hStdError;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct PROCESS_INFORMATION { public IntPtr hProcess, hThread; public int dwProcessId, dwThreadId; }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool CreateProcess(string app, StringBuilder cmd, IntPtr pa, IntPtr ta, bool inherit, uint flags, IntPtr env, string dir, ref STARTUPINFO si, out PROCESS_INFORMATION pi);
        [DllImport("kernel32.dll")] private static extern bool CloseHandle(IntPtr h);
        [DllImport("kernel32.dll")] private static extern bool IsProcessInJob(IntPtr process, IntPtr job, out bool result);
    }
}
