using System;
using System.Collections.Generic;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Threading;

namespace FontDock
{
    [DataContract]
    internal sealed class Favorite
    {
        [DataMember] public string Id { get; set; }
        [DataMember] public string Chinese { get; set; }
        [DataMember] public string English { get; set; }

        [DataMember(EmitDefaultValue = false)] public string Name { get; set; }

        public string Caption { get { return string.IsNullOrWhiteSpace(Name) ? Fonts : Name; } }
        public string Description { get { return string.IsNullOrWhiteSpace(Name) ? Fonts : Name + "  ·  " + Fonts; } }
        public string Fonts
        {
            get
            {
                if (Chinese.Length == 0) return English + "（英文）";
                if (English.Length == 0) return Chinese + "（中文）";
                if (string.Equals(Chinese, English, StringComparison.OrdinalIgnoreCase)) return Chinese;
                return Chinese + "  /  " + English;
            }
        }
    }

    internal sealed class FontDockException : Exception
    {
        public FontDockException(string message) : base(message) { }
    }

    [DataContract]
    internal sealed class PreferredFonts
    {
        [DataMember] public string Chinese { get; set; }
        [DataMember] public string English { get; set; }
    }

    internal static partial class FavoriteStore
    {
        public const int Limit = 50;
        private static readonly string DirectoryPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "FontDock", "Data");
        private static readonly string FavoritesPath = Path.Combine(DirectoryPath, "favorites.json");
        private static readonly string PreferencesPath = Path.Combine(DirectoryPath, "preferences.json");

        public static List<Favorite> Read()
        {
            return ReadConfig(FavoritesPath, Defaults, ValidFavorites);
        }

        public static PreferredFonts ReadPreferences()
        {
            return ReadConfig(PreferencesPath, DefaultPreferences, ValidPreferences);
        }

        private static T ReadConfig<T>(string path, Func<T> defaults, Predicate<T> valid) where T : class
        {
            try
            {
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
                {
                    if (stream.Length > 1024 * 1024) throw new SerializationException();
                    var settings = (T)new DataContractJsonSerializer(typeof(T)).ReadObject(stream);
                    if (settings == null || !valid(settings)) throw new SerializationException();
                    return settings;
                }
            }
            catch (FileNotFoundException) { return defaults(); }
            catch (DirectoryNotFoundException) { return defaults(); }
            catch (SerializationException)
            {
                throw new FontDockException("无法读取字体配置。请检查 " + path + "。");
            }
        }

        public static void Change(Action<List<Favorite>> edit)
        {
            Directory.CreateDirectory(DirectoryPath);
            using (OpenWriteLock())
            {
                var favorites = Read();
                edit(favorites);
                if (!ValidFavorites(favorites)) throw new FontDockException("收藏包含无效的名称或字体。");
                WriteConfig(FavoritesPath, favorites);
            }
        }

        public static void SavePreferences(PreferredFonts original, PreferredFonts edited)
        {
            Directory.CreateDirectory(DirectoryPath);
            using (OpenWriteLock())
            {
                var current = ReadPreferences();
                if (Conflict(original.Chinese, edited.Chinese, current.Chinese) ||
                    Conflict(original.English, edited.English, current.English))
                    throw new FontDockException("同一项首选字体已在其他窗口更改，请重新打开设置。");
                if (edited.Chinese != original.Chinese) current.Chinese = edited.Chinese;
                if (edited.English != original.English) current.English = edited.English;
                if (!ValidPreferences(current))
                    throw new FontDockException("请为至少一种语言设置首选字体。");
                WriteConfig(PreferencesPath, current);
            }
        }

        private static void WriteConfig<T>(string path, T settings)
        {
            string pending = Path.Combine(DirectoryPath, Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                using (var stream = new FileStream(pending, FileMode.CreateNew, FileAccess.Write))
                {
                    new DataContractJsonSerializer(typeof(T)).WriteObject(stream, settings);
                    stream.Flush(true);
                }
                if (File.Exists(path)) File.Replace(pending, path, path + ".bak");
                else
                {
                    File.Move(pending, path);
                    if (!File.Exists(path + ".bak")) File.Copy(path, path + ".bak");
                }
            }
            finally { File.Delete(pending); }
        }

        private static FileStream OpenWriteLock()
        {
            for (int attempt = 0; ; attempt++)
            {
                try
                {
                    return new FileStream(Path.Combine(DirectoryPath, "favorites.lock"),
                        FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
                }
                catch (IOException error)
                {
                    const int SharingViolation = 32;
                    if ((error.HResult & 0xffff) != SharingViolation || attempt == 15) throw;
                    Thread.Sleep(30);
                }
            }
        }

        private static bool IsId(string id)
        {
            Guid parsed;
            return Guid.TryParseExact(id, "N", out parsed);
        }

        private static bool IsFontName(string name)
        {
            if (name == null || name.Length > 128) return false;
            try { System.Xml.XmlConvert.VerifyXmlChars(name); return true; }
            catch (System.Xml.XmlException) { return false; }
        }

        private static List<Favorite> Defaults()
        {
            return new List<Favorite>
            {
                new Favorite { Id = "3bc685850cab460b904c6b2e2c9c83fc", Chinese = "等线", English = "" },
                new Favorite { Id = "922124de047747939998be02ebc683ee", Chinese = "宋体", English = "" },
                new Favorite { Id = "aca1aa9c068e4ad9a37ff69b7ef46b04", Chinese = "黑体", English = "" },
                new Favorite { Id = "321a36f070a24415a4ec62bf7558b76e", Chinese = "", English = "Times New Roman" },
                new Favorite { Id = "cd432c7617174accbb382b3bb1d0e462", Chinese = "Yu Mincho", English = "" },
                new Favorite { Id = "ef41a4a010ea447495863189feabaa50", Chinese = "", English = "Arial" }
            };
        }
    }

    internal sealed class FontCatalog
    {
        private readonly Dictionary<string, string> names =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        public FontCatalog()
        {
            using (var installed = new InstalledFontCollection())
            {
                foreach (var family in installed.Families)
                {
                    using (family)
                    {
                        string name = family.GetName(0x0409);
                        names[family.Name] = name;
                        names[family.GetName(0x0804)] = name;
                        names[name] = name;
                    }
                }
            }
        }

        public string[] Choices()
        {
            return names.Keys.OrderBy(name => name, StringComparer.Create(
                CultureInfo.GetCultureInfo("zh-CN"), true)).ToArray();
        }

        public string Resolve(string userInput)
        {
            string input = userInput.Trim();
            if (input.Length == 0) return input;
            string name;
            if (names.TryGetValue(input, out name)) return name;
            throw new FontDockException("Windows 未找到字体「" + input + "」。请选择列表中的字体。");
        }

        public bool SameName(string first, string second)
        {
            string firstName;
            string secondName;
            if (!names.TryGetValue(first, out firstName)) firstName = first;
            if (!names.TryGetValue(second, out secondName)) secondName = second;
            return string.Equals(firstName, secondName, StringComparison.OrdinalIgnoreCase);
        }
    }
}
