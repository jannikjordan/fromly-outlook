using System.IO;
using System.Runtime.Serialization.Json;
using System.Text;

namespace Fromly.Core
{
    /// <summary>JSON via the framework's DataContract serializer, so the add-in has no dependencies.</summary>
    internal static class Json
    {
        private static DataContractJsonSerializer Serializer<T>() =>
            new DataContractJsonSerializer(typeof(T), new DataContractJsonSerializerSettings
            {
                UseSimpleDictionaryFormat = true,
            });

        internal static T Read<T>(Stream stream) => (T)Serializer<T>().ReadObject(stream);

        internal static T Parse<T>(string json)
        {
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(json)))
            {
                return Read<T>(stream);
            }
        }

        internal static string Write<T>(T value)
        {
            using (var stream = new MemoryStream())
            {
                Serializer<T>().WriteObject(stream, value);
                return Encoding.UTF8.GetString(stream.ToArray());
            }
        }
    }
}
