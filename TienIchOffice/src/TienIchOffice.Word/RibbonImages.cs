using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace TienIchWord
{
    internal sealed class RibbonPicture : AxHost
    {
        RibbonPicture() : base("59EE46BA-677D-4d20-BF10-8D8067CB8B33") { }
        internal static object Wrap(Image image) => GetIPictureDispFromPicture(image);
    }

    internal static class RibbonImages
    {
        static readonly Dictionary<string, object> Cache = new Dictionary<string, object>();

        internal static object Load(string name)
        {
            if (string.IsNullOrEmpty(name)) return null;
            if (Cache.TryGetValue(name, out object cached)) return cached;

            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("TienIchWord.icons." + name + ".png"))
            {
                if (stream == null) return null;
                using (var image = Image.FromStream(stream))
                {
                    object wrapped = RibbonPicture.Wrap(image);
                    Cache[name] = wrapped;
                    return wrapped;
                }
            }
        }
    }
}
