using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Fromly.Core;
using Microsoft.Win32;
using Ol = Microsoft.Office.Interop.Outlook;

namespace Fromly.Outlook
{
    /// <summary>
    /// Read-only access to the user's Outlook signatures: the files in the signatures folder and
    /// the per-account defaults Outlook keeps in the profile registry. Nothing here writes.
    /// </summary>
    internal sealed class SignatureStore
    {
        // Larger files are not signatures someone typed; reading them on the UI thread would stall Outlook.
        private const long MaxFileBytes = 1024 * 1024;

        // Pictures of a signature: logos and banners, a few MB at most.
        private const long MaxImageBytes = 4 * 1024 * 1024;

        // The mail account keys of a MAPI profile live under this fixed subkey.
        private const string AccountsKey = "9375CFF0413111d3B88A00104B2A6676";

        private readonly string _officeKey;
        private readonly string _profileName;

        internal SignatureStore(string outlookVersion, string profileName)
        {
            var major = (outlookVersion ?? "16").Split('.')[0];
            _officeKey = $@"Software\Microsoft\Office\{major}.0";
            _profileName = profileName ?? "";
        }

        /// <summary>
        /// %APPDATA%\Microsoft\&lt;name&gt;; Outlook localizes the folder name and records it in
        /// Common\General\Signatures. Null when the folder is missing or redirected elsewhere.
        /// </summary>
        internal string Folder()
        {
            var root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft");
            var name = ReadString(_officeKey + @"\Common\General", "Signatures");
            if (!Signature.IsValidName(name))
            {
                name = "Signatures";
            }
            var folder = Path.Combine(root, name);
            return IsPlainDirectory(root) && IsPlainDirectory(folder) ? folder : null;
        }

        /// <summary>Names of the HTML signatures, sorted; empty when there is no folder.</summary>
        internal List<string> Names()
        {
            try
            {
                var folder = Folder();
                if (folder == null)
                {
                    return new List<string>();
                }
                return Signature.Names(Directory.EnumerateFiles(folder, "*.htm").Select(Path.GetFileNameWithoutExtension));
            }
            catch (Exception ex)
            {
                Log.Error("Listing signatures failed", ex);
                return new List<string>();
            }
        }

        /// <summary>The signature's text in the given format (".htm" or ".txt"), or null if it cannot be read safely.</summary>
        internal string Read(string name, string extension)
        {
            var path = SafePath(name, extension);
            return path == null ? null : Signature.DecodeFile(File.ReadAllBytes(path));
        }

        // Full path of a signature file, or null unless it is a regular, small file directly in the folder.
        private string SafePath(string name, string extension)
        {
            var folder = Folder();
            if (folder == null || !Signature.IsValidName(name))
            {
                return null;
            }
            var path = Path.GetFullPath(Path.Combine(folder, name + extension));
            // The name is already a plain file name; this is the second fence against leaving the folder.
            if (!string.Equals(Path.GetDirectoryName(path), folder.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }
            var file = new FileInfo(path);
            return file.Exists && file.Length <= MaxFileBytes && (file.Attributes & FileAttributes.ReparsePoint) == 0 ? path : null;
        }

        /// <summary>
        /// Full path of a picture a signature links relatively (usually "&lt;name&gt;_files\image001.png"),
        /// or null unless it is a regular, not too large file inside the folder reached through
        /// plain directories only.
        /// </summary>
        internal string ImagePath(string url)
        {
            var folder = Folder();
            var relative = Signature.RelativeImagePath(url);
            if (folder == null || relative == null)
            {
                return null;
            }
            try
            {
                var path = Path.GetFullPath(Path.Combine(folder, relative));
                var prefix = folder.TrimEnd('\\') + "\\";
                if (!path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }
                // Each folder between the signature folder and the file must be a real directory, so a
                // link cannot lead the read elsewhere.
                var dirs = new List<string>();
                for (var dir = Path.GetDirectoryName(path); dir.Length >= prefix.Length; dir = Path.GetDirectoryName(dir))
                {
                    dirs.Add(dir);
                }
                // Top down, so no link below a checked folder is ever followed.
                dirs.Reverse();
                if (!dirs.All(IsPlainDirectory))
                {
                    return null;
                }
                var file = new FileInfo(path);
                return file.Exists && file.Length <= MaxImageBytes && (file.Attributes & FileAttributes.ReparsePoint) == 0 ? path : null;
            }
            catch (Exception ex) when (ex is ArgumentException || ex is NotSupportedException || ex is PathTooLongException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return null;
            }
        }

        /// <summary>
        /// The signature Outlook itself uses for an account: a name, <see cref="Signature.NoneValue"/>
        /// when the account has none set, or null when the account or the named file is unknown.
        /// </summary>
        internal string OutlookDefault(Ol.Account account, bool isReplyOrForward)
        {
            if (account == null || _profileName.IndexOf('\\') >= 0)
            {
                return null;
            }
            try
            {
                var names = new[] { SafeGet(() => account.DisplayName), SafeGet(() => account.SmtpAddress), SafeGet(() => account.UserName) };
                using (var accounts = Registry.CurrentUser.OpenSubKey($@"{_officeKey}\Outlook\Profiles\{_profileName}\{AccountsKey}"))
                {
                    if (accounts == null)
                    {
                        return null;
                    }
                    foreach (var keyName in accounts.GetSubKeyNames())
                    {
                        using (var key = accounts.OpenSubKey(keyName))
                        {
                            var accountName = Signature.DecodeRegistryText(key?.GetValue("Account Name"));
                            if (accountName == null || !names.Any(n => Address.Same(n, accountName)))
                            {
                                continue;
                            }
                            var value = key.GetValue(isReplyOrForward ? "Reply-Forward Signature" : "New Signature");
                            if (value == null)
                            {
                                return Signature.NoneValue;
                            }
                            var name = Signature.DecodeRegistryName(value);
                            // A roaming signature can be named here without a local file; then it is unknown.
                            return name != null && SafePath(name, ".htm") != null ? name : null;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error("Reading Outlook's signature defaults failed", ex);
            }
            return null;
        }

        private static string ReadString(string key, string value)
        {
            try
            {
                using (var k = Registry.CurrentUser.OpenSubKey(key))
                {
                    return Signature.DecodeRegistryText(k?.GetValue(value));
                }
            }
            catch
            {
                return null;
            }
        }

        private static bool IsPlainDirectory(string path)
        {
            try
            {
                var dir = new DirectoryInfo(path);
                return dir.Exists && (dir.Attributes & FileAttributes.ReparsePoint) == 0;
            }
            catch
            {
                return false;
            }
        }

        private static string SafeGet(Func<string> read)
        {
            try
            {
                return read();
            }
            catch
            {
                return null;
            }
        }
    }
}
