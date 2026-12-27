using System;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace PowerPanes.AddIn
{
    /// <summary>
    /// What latest.json says. tools/publish.ps1 writes that file, so a name changed here has
    /// to change there.
    /// </summary>
    [DataContract]
    internal sealed class Release
    {
        [DataMember(Name = "version")] internal string VersionText { get; private set; }
        [DataMember(Name = "url")] internal string Url { get; private set; }
        [DataMember(Name = "sha256")] internal string Sha256 { get; private set; }

        /// <summary>One or two sentences on what is new, shown before anything is downloaded.</summary>
        [DataMember(Name = "notes")] internal string Notes { get; private set; }

        /// <summary>Made by tools/update-key.ps1 with the key only the owner has. Base64.</summary>
        [DataMember(Name = "signature")] internal string Signature { get; private set; }

        /// <summary>Always three numbers, so 0.3.0 and an assembly's 0.3.0.0 compare as equal.</summary>
        internal Version Version { get { return UpdateFeed.ThreeParts(System.Version.Parse(VersionText)); } }
    }

    /// <summary>
    /// Finds and fetches a new version. No PowerPoint and no windows in here, so
    /// tools/check-updates.ps1 can drive it.
    /// </summary>
    internal static class UpdateFeed
    {
        /// <summary>
        /// WHERE EVERY INSTALLED COPY LOOKS. Moving it strands everybody who already has the
        /// add-in, which is why it is an address on the owner's own domain and not a GitHub
        /// one: the file found here says where the download is, and THAT can point anywhere
        /// and change with every release.
        ///
        /// THE SITE IS NOT TRUSTED, ONLY THE SIGNATURE IS. Whoever controls the site controls
        /// every field in the file, the fingerprint included, so a release also has to be
        /// signed with a key that is on neither GitHub, the site, nor any machine of ours.
        /// </summary>
        internal const string Address = "https://jordantadic.com/powerpanes/latest.json";

        private const int MaxFeedBytes = 64 * 1024;
        private const int MaxSetupBytes = 50 * 1024 * 1024;

        internal static Version ThreeParts(Version version)
        {
            return new Version(version.Major, version.Minor, Math.Max(0, version.Build));
        }

        /// <summary>
        /// Encrypted connections only, so nobody on the same network can swap the file. This
        /// PC itself is the exception, for trying a release before it is public.
        /// </summary>
        internal static bool IsAllowed(string address)
        {
            Uri uri;
            return Uri.TryCreate(address, UriKind.Absolute, out uri)
                   && (uri.Scheme == Uri.UriSchemeHttps || (uri.Scheme == Uri.UriSchemeHttp && uri.IsLoopback));
        }

        /// <summary>Reads latest.json, or throws saying what is wrong with it.</summary>
        internal static Release Read(string address, string publicKey)
        {
            return Parse(Get(address, MaxFeedBytes), publicKey);
        }

        /// <summary>
        /// The public half of the owner's key, from update-key.xml, or null in a build made
        /// without that file. Null refuses every update: a missing key must never mean that
        /// signatures are not checked.
        /// </summary>
        internal static string PublicKey()
        {
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("update-key.xml"))
            {
                if (stream == null) return null;
                using (var reader = new StreamReader(stream)) return reader.ReadToEnd();
            }
        }

        /// <summary>
        /// Exactly what is signed, and the only place it is written down: publish.ps1 calls
        /// this too. The address is left out on purpose, so the download can be moved without
        /// the key. The notes are in, because they are shown to people as our words. They come
        /// last, so nothing in them can pass for one of the other lines.
        /// </summary>
        internal static byte[] SignedText(Version version, string sha256, string notes)
        {
            return Encoding.UTF8.GetBytes("PowerPanes update\n" + ThreeParts(version) + "\n"
                                          + sha256.ToUpperInvariant() + "\n" + notes);
        }

        private static bool IsSigned(Release release, string publicKey)
        {
            byte[] signature;
            try { signature = Convert.FromBase64String(release.Signature ?? string.Empty); }
            catch (FormatException) { return false; }
            using (RSA key = RSA.Create())
            {
                key.FromXmlString(publicKey);
                return key.VerifyData(SignedText(release.Version, release.Sha256, release.Notes), signature,
                                      HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
            }
        }

        internal static Release Parse(byte[] json, string publicKey)
        {
            Release release;
            using (var stream = new MemoryStream(json))
                release = (Release)new DataContractJsonSerializer(typeof(Release)).ReadObject(stream);

            Version parsed;
            if (release == null || !System.Version.TryParse(release.VersionText, out parsed))
                throw new InvalidDataException("latest.json has no version number");
            if (!IsAllowed(release.Url))
                throw new InvalidDataException("latest.json does not give a secure download address");
            if (!Regex.IsMatch(release.Sha256 ?? string.Empty, "^[0-9A-Fa-f]{64}$"))
                throw new InvalidDataException("latest.json has no SHA-256 for the download");
            if (string.IsNullOrEmpty(publicKey))
                throw new InvalidOperationException("This copy of PowerPanes was built without the key that updates are checked with.");
            if (!IsSigned(release, publicKey))
                throw new InvalidDataException("The update is not signed by the maker of PowerPanes, so it was not used.");
            return release;
        }

        /// <summary>
        /// Downloads the installer and returns its path. The fingerprint is checked BEFORE
        /// the file is written, so a wrong or half-finished download never exists as
        /// something that could be run.
        /// </summary>
        internal static string Download(Release release, string folder)
        {
            byte[] setup = Get(release.Url, MaxSetupBytes);
            string got;
            using (SHA256 sha = SHA256.Create())
                got = BitConverter.ToString(sha.ComputeHash(setup)).Replace("-", string.Empty);
            if (!string.Equals(got, release.Sha256, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("The download does not match its fingerprint, so it was not used.");

            Directory.CreateDirectory(folder);
            // Named from the parsed version, never from anything in the address.
            string path = Path.Combine(folder, "PowerPanes-Setup-" + release.Version + ".exe");
            File.WriteAllBytes(path, setup);
            return path;
        }

        private static byte[] Get(string address, int limit)
        {
            if (!IsAllowed(address)) throw new InvalidOperationException("Not a secure address: " + address);

            // PowerPoint decides this setting, not us, and an old value would refuse every
            // modern site. SystemDefault (0) already means "whatever Windows allows".
            if (ServicePointManager.SecurityProtocol != 0)
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;

            var request = (HttpWebRequest)WebRequest.Create(address);
            request.UserAgent = "PowerPanes";
            request.Timeout = request.ReadWriteTimeout = 20000;
            request.CachePolicy = new System.Net.Cache.RequestCachePolicy(
                System.Net.Cache.RequestCacheLevel.NoCacheNoStore);
            // Office networks often sit behind a proxy that wants the Windows sign-in.
            if (request.Proxy != null) request.Proxy.Credentials = CredentialCache.DefaultCredentials;

            using (var response = (HttpWebResponse)request.GetResponse())
            using (Stream from = response.GetResponseStream())
            using (var to = new MemoryStream())
            {
                if (!IsAllowed(response.ResponseUri.AbsoluteUri))
                    throw new InvalidOperationException("Sent on to an address that is not secure.");
                var buffer = new byte[81920];
                int read;
                while ((read = from.Read(buffer, 0, buffer.Length)) > 0)
                {
                    if (to.Length + read > limit) throw new InvalidDataException("The file is far larger than it should be.");
                    to.Write(buffer, 0, read);
                }
                return to.ToArray();
            }
        }
    }
}
