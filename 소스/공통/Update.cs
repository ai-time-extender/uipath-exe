using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;

namespace UiPathConv
{
    // New versions come from the latest GitHub release, built there by .github/ci.ps1:
    // <Name>.version.txt (version, SHA-256, what changed) and <Name>.exe. Same scheme as 임가공잔량차감.
    public class UpdateInfo { public Version Version; public string Hash, Notes; }

    public static class Updater
    {
        // The repository's release address. Change it here if the repository is renamed.
        const string Base = "https://github.com/ai-time-extender/uipath-exe/releases/latest/download/";
        const int MaxSize = 30 * 1024 * 1024;

        // Each program's file name in the release (ASCII: GitHub renames other characters), set by Program.Main
        public static string Name;

        public static string Exe { get { return Assembly.GetExecutingAssembly().Location; } }
        public static Version Current { get { var v = Assembly.GetExecutingAssembly().GetName().Version; return new Version(v.Major, v.Minor, v.Build); } }

        // True right after an update: the previous program is still lying next to the new one
        public static bool CleanOld()
        {
            bool any = false;
            try
            {
                foreach (var f in Directory.GetFiles(Path.GetDirectoryName(Exe), Path.GetFileName(Exe) + ".old*"))
                {
                    any = true;
                    for (int i = 0; i < 20; i++) try { File.Delete(f); break; } catch { System.Threading.Thread.Sleep(100); }
                }
            }
            catch { }
            return any;
        }

        static byte[] Get(string name, int timeout)
        {
            ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; // TLS 1.2
            var q = (HttpWebRequest)WebRequest.Create(Base + name); q.Timeout = q.ReadWriteTimeout = timeout; q.UserAgent = "UiPathConv"; q.CachePolicy = new System.Net.Cache.RequestCachePolicy(System.Net.Cache.RequestCacheLevel.NoCacheNoStore);
            using (var r = q.GetResponse()) using (var i = r.GetResponseStream()) using (var o = new MemoryStream())
            {
                var b = new byte[65536]; int n; while ((n = i.Read(b, 0, b.Length)) > 0) { o.Write(b, 0, n); if (o.Length > MaxSize) throw new InvalidDataException("size"); } return o.ToArray();
            }
        }

        // null when there is nothing newer, no internet, a private repository, or the answer is not a version file
        public static UpdateInfo Check()
        {
            if (string.IsNullOrEmpty(Name)) return null;
            try
            {
                var l = Encoding.UTF8.GetString(Get(Name + ".version.txt", 8000)).TrimStart('\uFEFF').Replace("\r", "").Split('\n'); Version v;
                if (l.Length < 2 || !Version.TryParse(l[0].Trim(), out v) || l[1].Trim().Length != 64) return null; v = new Version(v.Major, v.Minor, Math.Max(0, v.Build));
                return v > Current ? new UpdateInfo { Version = v, Hash = l[1].Trim().ToUpperInvariant(), Notes = string.Join("\n", l.Skip(2)).Trim() } : null;
            }
            catch { return null; }
        }

        // The running program cannot be overwritten but can be renamed, so it steps aside and is deleted on the next start
        public static void Install(UpdateInfo u)
        {
            string exe = Exe, neu = exe + ".new", old = exe + ".old" + DateTime.Now.Ticks; byte[] data;
            try { data = Get(Name + ".exe", 60000); } catch (WebException) { throw new UserError("새 버전을 내려받지 못했습니다. 인터넷 연결을 확인하고 다음에 다시 해 주세요.\n지금 버전은 그대로 쓸 수 있습니다."); }
            using (var h = SHA256.Create()) if (BitConverter.ToString(h.ComputeHash(data)).Replace("-", "") != u.Hash) throw new UserError("내려받은 파일이 올바르지 않아 업데이트하지 않았습니다.\n지금 버전은 그대로 쓸 수 있습니다.");
            try
            {
                File.WriteAllBytes(neu, data); var f = FileVersionInfo.GetVersionInfo(neu);
                if (new Version(f.FileMajorPart, f.FileMinorPart, f.FileBuildPart) != u.Version) { File.Delete(neu); throw new UserError("내려받은 파일의 버전이 안내와 달라 업데이트하지 않았습니다.\n지금 버전은 그대로 쓸 수 있습니다."); }
                File.Move(exe, old); try { File.Move(neu, exe); } catch { File.Move(old, exe); throw; }
            }
            catch (Exception e)
            {
                try { File.Delete(neu); } catch { }
                if (e is UnauthorizedAccessException || e is IOException) throw new UserError("프로그램이 있는 폴더에 쓸 수 없어 업데이트하지 못했습니다.\n바탕화면처럼 쓸 수 있는 폴더로 옮긴 뒤 다시 실행해 주세요.\n\n" + e.Message);
                throw;
            }
        }
    }
}
