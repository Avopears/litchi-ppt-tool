using System;
using System.IO;
using System.Reflection;

namespace PptSelectionExport
{
    /// <summary>
    /// Updating: versions, what GitHub answers, and downloading and checking the installer, against the real GitHub
    /// (its newest release must be the version being built). Nothing is installed. Run with update.ps1 in this folder.
    /// </summary>
    internal static class UpdateTests
    {
        static int failed;
        static void Check(string name, bool ok, string detail)
        {
            Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (detail != null ? "  [" + detail + "]" : ""));
            if (!ok) failed++;
        }

        [STAThread]
        static int Main(string[] args)
        {
            string outDir = Path.Combine(Path.GetTempPath(), "Litchi Update Tests");
            Directory.CreateDirectory(outDir);

            // ---- versions
            Check("tag v1.12.0", Updater.ParseTag("v1.12.0").Equals(new Version(1, 12, 0)), null);
            Check("tag 1.12 is 1.12.0", Updater.ParseTag("1.12").Equals(new Version(1, 12, 0)), null);
            Check("tags that are not versions", Updater.ParseTag("latest") == null && Updater.ParseTag("v1.2.3-beta") == null && Updater.ParseTag(null) == null, null);
            Check("1.12.0 newer than 1.11.1", Updater.IsNewer(new Version(1, 12, 0), new Version(1, 11, 1, 0)), null);
            Check("1.11.1 not newer than 1.11.1.0", !Updater.IsNewer(new Version(1, 11, 1), new Version(1, 11, 1, 0)), null);
            Check("1.10.9 not newer than 1.11.1", !Updater.IsNewer(new Version(1, 10, 9), new Version(1, 11, 1)), null);
            Check("1.11.10 newer than 1.11.9 (numbers, not text)", Updater.IsNewer(new Version(1, 11, 10), new Version(1, 11, 9)), null);
            Version built = Updater.ParseTag(args.Length > 0 ? args[0] : null);     // the version in src\Connect.cs, from update.ps1
            Check("the version being built is known", built != null, args.Length > 0 ? args[0] : "none given");

            // ---- what the API says
            string json = "{\"tag_name\":\"v2.0.1\",\"html_url\":\"https://github.com/Avopears/litchi-ppt-tool/releases/tag/v2.0.1\",\"body\":\"x \\\"y\\\" \\u4e2d\",\"assets\":[" +
                "{\"name\":\"notes.txt\",\"size\":5,\"browser_download_url\":\"https://github.com/Avopears/litchi-ppt-tool/releases/download/v2.0.1/notes.txt\"}," +
                "{\"name\":\"Litchi-Setup-2.0.1.exe\",\"size\":1234,\"digest\":\"sha256:ABCDEF\",\"browser_download_url\":\"https://github.com/Avopears/litchi-ppt-tool/releases/download/v2.0.1/Litchi-Setup-2.0.1.exe\"}]}";
            ReleaseInfo r = Updater.ParseRelease(json);
            Check("parse: version, installer, size, sha", r.Version.Equals(new Version(2, 0, 1)) && r.AssetName == "Litchi-Setup-2.0.1.exe" && r.Size == 1234 && r.Sha256 == "abcdef",
                r.Version + " " + r.AssetName + " " + r.Size + " " + r.Sha256);
            r = Updater.ParseRelease("{\"tag_name\":\"v2.0.1\",\"assets\":[{\"name\":\"Litchi-Setup-2.0.1.exe\",\"size\":9,\"browser_download_url\":\"https://evil.example.com/Litchi-Setup-2.0.1.exe\"}]}");
            Check("parse: an installer anywhere but this repository's releases is not taken", r.AssetUrl == null, r.AssetUrl);
            r = Updater.ParseRelease("{\"tag_name\":\"v2.0.1\",\"assets\":[{\"name\":\"Litchi-Setup-2.0.1.exe\",\"size\":9,\"browser_download_url\":\"https://github.com/Avopears/litchi-ppt-tool/releases/download/v2.0.1/Litchi-Setup-2.0.1.exe\"}]}");
            Check("parse: no digest, no sha", r.AssetUrl != null && r.Sha256 == null && r.PageUrl != null, r.PageUrl);
            Check("parse: not a version tag", Updater.ParseRelease("{\"tag_name\":\"nightly\"}") == null, null);

            // ---- GitHub itself
            ReleaseInfo latest = null;
            try { latest = Updater.Latest(); } catch (Exception ex) { Console.WriteLine(ex); }
            Check("GitHub: latest release found, with installer and SHA-256 (" + (latest != null && latest.Size > 0 ? "API" : "release pages") + ")",
                latest != null && latest.Version != null && latest.AssetUrl != null && latest.Sha256 != null && latest.Sha256.Length == 64,
                latest == null ? "null" : latest.Version + " " + latest.AssetUrl + " " + latest.Size + " " + latest.Sha256);
            string page = "<ul><li class=\"Box-row\"><a href=\"/Avopears/litchi-ppt-tool/releases/download/v3.0.0/Litchi-Setup-3.0.0.exe\" rel=\"nofollow\">x</a>" +
                "<span>sha256:" + new string('a', 64) + "</span></li><li><a href=\"/Avopears/litchi-ppt-tool/archive/refs/tags/v3.0.0.zip\">Source</a></li></ul>";
            Check("release page: the digest of the installer's own item", Updater.DigestOnPage(page, "https://github.com/Avopears/litchi-ppt-tool/releases/download/v3.0.0/Litchi-Setup-3.0.0.exe") == new string('a', 64), null);
            Check("release page: no digest for a file not listed", Updater.DigestOnPage(page, "https://github.com/Avopears/litchi-ppt-tool/releases/download/v3.0.0/Litchi-Setup-3.0.1.exe") == null, null);
            Check("GitHub: no release newer than the version being built", latest != null && built != null && !Updater.IsNewer(latest.Version, built), latest == null ? null : latest.Version.ToString());

            MethodInfo fromPage = typeof(Updater).GetMethod("FromLatestPage", BindingFlags.NonPublic | BindingFlags.Static);
            ReleaseInfo viaPage = null;
            try { viaPage = (ReleaseInfo)fromPage.Invoke(null, null); } catch (Exception ex) { Console.WriteLine(ex); }
            Check("GitHub release pages: same version, installer address and SHA-256", viaPage != null && latest != null && viaPage.Version.Equals(latest.Version) && viaPage.AssetUrl == latest.AssetUrl && viaPage.Sha256 != null && viaPage.Sha256 == latest.Sha256,
                viaPage == null ? "null" : viaPage.Version + " " + viaPage.AssetUrl + " " + viaPage.PageUrl + " " + viaPage.Sha256);

            string path = null;
            long lastDone = 0, lastTotal = 0; int calls = 0;
            try { path = Updater.Download(latest, delegate (long d, long t) { lastDone = d; lastTotal = t; calls++; }, delegate { return false; }); }
            catch (Exception ex) { Console.WriteLine(ex); }
            Check("download: whole, checked, progress reported", path != null && File.Exists(path) && new FileInfo(path).Length == lastDone && lastTotal == lastDone && calls > 0,
                path + " " + lastDone + "/" + lastTotal + " in " + calls);
            Check("download: SHA-256 as GitHub gives it", path != null && Updater.Sha256(path) == latest.Sha256, path == null ? null : Updater.Sha256(path));
            Check("download: no .part left", Directory.GetFiles(Updater.Folder, "*.part").Length == 0, null);

            // a file with one byte changed, or a version other than the release's, is turned away
            if (path != null)
            {
                string bad = Path.Combine(outDir, "tampered.exe");
                File.Copy(path, bad, true);
                byte[] b = File.ReadAllBytes(bad); b[b.Length - 100] ^= 0x55; File.WriteAllBytes(bad, b);
                Check("verify: one byte changed is turned away", Throws(delegate { Updater.Verify(bad, latest); }), null);
                var noDigest = new ReleaseInfo { Version = latest.Version, AssetName = latest.AssetName, AssetUrl = latest.AssetUrl, Size = latest.Size };
                Check("verify: without a digest the right file passes", !Throws(delegate { Updater.Verify(path, noDigest); }), null);
                var otherVersion = new ReleaseInfo { Version = new Version(9, 9, 9), AssetName = latest.AssetName, AssetUrl = latest.AssetUrl };
                Check("verify: a file whose version is not the release's is turned away", Throws(delegate { Updater.Verify(path, otherVersion); }), null);
                string notExe = Path.Combine(outDir, "notexe.exe");
                File.WriteAllText(notExe, "hello");
                Check("verify: not a program", Throws(delegate { Updater.Verify(notExe, new ReleaseInfo { Version = latest.Version }); }), null);
            }

            // cancelled half way: nothing left behind
            bool cancelled = false;
            try { Updater.Download(latest, null, delegate { return true; }); }
            catch (OperationCanceledException) { cancelled = true; }
            catch (Exception ex) { Console.WriteLine(ex); }
            Check("download: cancelling stops it and leaves no file", cancelled && Directory.GetFiles(Updater.Folder).Length == 0, string.Join(",", Directory.GetFiles(Updater.Folder)));

            try { Directory.Delete(outDir, true); Directory.Delete(Updater.Folder, true); } catch { }
            Console.WriteLine(failed == 0 ? "ALL PASSED" : failed + " FAILED");
            return failed;
        }

        static bool Throws(Action a)
        {
            try { a(); return false; }
            catch (InvalidDataException) { return true; }
        }
    }
}
