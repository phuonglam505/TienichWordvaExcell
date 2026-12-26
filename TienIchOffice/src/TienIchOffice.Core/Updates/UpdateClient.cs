using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Web.Script.Serialization;
using TienIchOffice.Core.Codes;

namespace TienIchOffice.Core.Updates
{
    public sealed class UpdateManifestInfo
    {
        public string Product { get; set; } = "";
        public string LatestVersion { get; set; } = "";
        public string DisplayVersion => AppInfo.FormatDisplayVersion(LatestVersion);
        public string InstallerFileName { get; set; } = "";
        public string ExpectedSha256 { get; set; } = "";
        public string ReleaseNotes { get; set; } = "";
        public string PublishedAt { get; set; } = "";
        public string DownloadUrl => AppInfo.ReleaseDownloadBase + Uri.EscapeDataString(InstallerFileName);
    }

    public static class UpdateClient
    {
        public static UpdateManifestInfo FetchManifest(OfficeHostKind host, string manifestUrl = null)
        {
            string url = string.IsNullOrEmpty(manifestUrl)
                ? AppInfo.ReleaseDownloadBase + "latest.json"
                : manifestUrl;
            string json = Encoding.UTF8.GetString(HttpHelper.GetBytes(url, 20000));
            return ParseManifest(json, AppInfo.ProductKey(host));
        }

        public static UpdateManifestInfo ParseManifest(string json, string productKey)
        {
            if (productKey != "word" && productKey != "excel")
                throw new ArgumentException("Sản phẩm không hợp lệ: " + productKey);

            var data = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(json);
            if (data == null)
                throw new InvalidDataException("Không đọc được tệp latest.json.");

            string version = Field(data, productKey + "Version");
            string asset = Field(data, productKey + "Installer");
            string sha = Field(data, productKey + "Sha256");
            string notes = Field(data, productKey + "Notes");
            string published = Field(data, "publishedAt");

            // Validate version format
            AppInfo.ParseVersionParts(version);

            if (string.IsNullOrWhiteSpace(asset) ||
                Path.GetFileName(asset) != asset ||
                asset.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            {
                throw new InvalidDataException("Tên bộ cài trong latest.json không hợp lệ.");
            }

            if (!IsValidSha256Hex(sha))
                throw new InvalidDataException("Mã SHA-256 trong latest.json không hợp lệ.");

            return new UpdateManifestInfo
            {
                Product = productKey,
                LatestVersion = version.Trim(),
                InstallerFileName = asset.Trim(),
                ExpectedSha256 = sha.Trim().ToLowerInvariant(),
                ReleaseNotes = notes,
                PublishedAt = published
            };
        }

        public static bool IsNewerAvailable(string latestVersion, string currentVersion)
        {
            return AppInfo.CompareVersions(latestVersion, currentVersion) > 0;
        }

        public static string ComputeSha256Hex(byte[] bytes)
        {
            using (var sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(bytes);
                var sb = new StringBuilder(64);
                foreach (byte b in hash) sb.Append(b.ToString("x2"));
                return sb.ToString();
            }
        }

        public static bool IsValidSha256Hex(string value)
        {
            if (string.IsNullOrEmpty(value) || value.Length != 64) return false;
            foreach (char c in value)
            {
                bool ok = (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F');
                if (!ok) return false;
            }
            return true;
        }

        public static string SaveVerifiedInstaller(UpdateManifestInfo info, byte[] installerBytes)
        {
            if (installerBytes == null || installerBytes.Length < 4096 || installerBytes.Length > 150 * 1024 * 1024)
                throw new InvalidDataException("Kích thước bộ cài tải về không hợp lệ.");

            string actual = ComputeSha256Hex(installerBytes);
            if (!string.Equals(actual, info.ExpectedSha256, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Mã SHA-256 của bộ cài tải về không khớp. Tệp không được lưu và không được chạy.");

            string folder = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                info.Product == "excel" ? "TienIchExcel" : "TienIchWord",
                "Updates");
            Directory.CreateDirectory(folder);

            string target = Path.Combine(folder, info.Product + "-setup-" + info.DisplayVersion + ".exe");
            string temp = target + ".download";
            File.WriteAllBytes(temp, installerBytes);
            if (File.Exists(target)) File.Delete(target);
            File.Move(temp, target);
            return target;
        }

        static string Field(Dictionary<string, object> data, string name)
        {
            if (data != null && data.TryGetValue(name, out object val) && val != null)
                return Convert.ToString(val, System.Globalization.CultureInfo.InvariantCulture);
            return "";
        }
    }
}
