using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace FontDock
{
    [DataContract]
    internal sealed class Backup
    {
        [DataMember] public int Format { get; set; }
        [DataMember] public List<Favorite> Favorites { get; set; }
        [DataMember] public PreferredFonts Preferences { get; set; }
    }

    internal static partial class FavoriteStore
    {
        internal static string DataDirectory { get { return DirectoryPath; } }
        internal static string PreferenceFile { get { return PreferencesPath; } }
        internal static string ConfigPath(bool preferences) { return preferences ? PreferencesPath : FavoritesPath; }

        private static bool Conflict(string old, string next, string current)
        {
            return next != old && current != old && current != next;
        }

        private static PreferredFonts DefaultPreferences()
        {
            return new PreferredFonts { Chinese = "等线", English = "Times New Roman" };
        }

        private static bool ValidPreferences(PreferredFonts fonts)
        {
            return fonts != null && IsFontName(fonts.Chinese) && IsFontName(fonts.English)
                && (!string.IsNullOrWhiteSpace(fonts.Chinese) || !string.IsNullOrWhiteSpace(fonts.English));
        }

        private static bool ValidFavorites(List<Favorite> favorites)
        {
            return favorites != null && favorites.Count <= Limit && favorites.All(item => item != null && IsId(item.Id)
                && (item.Name == null || (item.Name.Length <= 40 && IsFontName(item.Name) && !item.Name.Any(char.IsControl)))
                && IsFontName(item.Chinese) && IsFontName(item.English)
                && (!string.IsNullOrWhiteSpace(item.Chinese) || !string.IsNullOrWhiteSpace(item.English)))
                && favorites.Select(item => item.Id).Distinct(StringComparer.OrdinalIgnoreCase).Count() == favorites.Count;
        }

        public static void Remove(Favorite previous)
        {
            Change(items => {
                var current = items.Find(item => item.Id == previous.Id);
                if (current == null || current.Chinese != previous.Chinese || current.English != previous.English ||
                    current.Name != previous.Name)
                    throw new FontDockException("此收藏已在另一个窗口中更改或删除。请重新打开管理窗口。");
                items.Remove(current);
            });
        }

        // Seed a verified fallback for existing 1.1.1 installations. Never rewrite originals on read.
        internal static void SeedBackups()
        {
            Directory.CreateDirectory(DirectoryPath);
            using (OpenWriteLock())
            {
                foreach (bool pref in new[] { false, true })
                {
                    string path = ConfigPath(pref);
                    if (!File.Exists(path) || File.Exists(path + ".bak")) continue;
                    try
                    {
                        if (pref) ReadPreferences(); else Read();
                        File.Copy(path, path + ".bak");
                    }
                    catch (FontDockException) { }
                }
            }
        }

        internal static bool CanRestore(bool pref)
        {
            string path = ConfigPath(pref) + ".bak";
            if (!File.Exists(path)) return false;
            try
            {
                if (pref) ReadConfig(path, DefaultPreferences, ValidPreferences);
                else ReadConfig(path, Defaults, ValidFavorites);
                return true;
            }
            catch (FontDockException) { return false; }
        }

        internal static void Recover(bool pref, bool useBackup, bool damagedOnly)
        {
            Directory.CreateDirectory(DirectoryPath);
            using (OpenWriteLock())
            {
                string path = ConfigPath(pref);
                bool damaged = false;
                try { if (pref) ReadPreferences(); else Read(); }
                catch (FontDockException) { damaged = true; }
                if (!damaged && damagedOnly) return;
                if (useBackup && !CanRestore(pref)) throw new FontDockException("未找到可用备份。");
                var fonts = pref && useBackup ? ReadConfig(path + ".bak", DefaultPreferences, ValidPreferences) : DefaultPreferences();
                var favorites = !pref && useBackup ? ReadConfig(path + ".bak", Defaults, ValidFavorites) : Defaults();
                if (damaged)
                {
                    string archive = path + ".damaged-" + Guid.NewGuid().ToString("N");
                    File.Move(path, archive);
                    try
                    {
                        if (pref) WriteConfig(path, fonts); else WriteConfig(path, favorites);
                    }
                    catch { if (!File.Exists(path)) File.Move(archive, path); throw; }
                }
                else if (pref) WriteConfig(path, fonts);
                else WriteConfig(path, favorites);
            }
        }

        private static bool ValidBackup(Backup data)
        {
            return data.Format == 1 && ValidFavorites(data.Favorites) && ValidPreferences(data.Preferences);
        }

        public static Backup LoadBackup(string file)
        {
            var data = ReadConfig<Backup>(file, () => null, ValidBackup);
            if (data == null) throw new FontDockException("请选择有效的 FontDock 备份。");
            return data;
        }

        public static void Export(string file)
        {
            string path = Path.GetFullPath(file);
            if (path.StartsWith(DirectoryPath + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                throw new FontDockException("请将备份保存到配置目录以外。");
            Directory.CreateDirectory(DirectoryPath);
            using (OpenWriteLock())
            {
                var data = new Backup { Format = 1, Favorites = Read(), Preferences = ReadPreferences() };
                string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    using (var output = new FileStream(temp, FileMode.CreateNew, FileAccess.Write))
                    {
                        new DataContractJsonSerializer(typeof(Backup)).WriteObject(output, data);
                        output.Flush(true);
                    }
                    if (File.Exists(path)) File.Replace(temp, path, null); else File.Move(temp, path);
                }
                finally { File.Delete(temp); }
            }
        }

        public static void Import(Backup data)
        {
            if (data == null || !ValidBackup(data)) throw new FontDockException("备份格式无效。");
            Directory.CreateDirectory(DirectoryPath);
            using (OpenWriteLock())
            {
                // Both originals must be readable. Recovery preserves malformed input separately.
                Read();
                ReadPreferences();
                bool existed = File.Exists(FavoritesPath);
                WriteConfig(FavoritesPath, data.Favorites);
                try { WriteConfig(PreferencesPath, data.Preferences); }
                catch
                {
                    if (existed) File.Replace(FavoritesPath + ".bak", FavoritesPath, null);
                    else File.Delete(FavoritesPath);
                    throw;
                }
            }
        }
    }
}
