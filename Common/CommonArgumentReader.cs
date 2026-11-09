using System;
using System.IO;
using Newtonsoft.Json.Linq;
using Office.Config;

namespace AutoOfficeMCP.Common
{
    /// <summary>
    /// Common 执行器共用的参数读取器。所有读取都不抛异常，并保留"未提供"与"空字符串"的差异，
    /// 由调用方决定参数缺失时返回哪个稳定错误码。
    /// </summary>
    internal static class CommonArgumentReader
    {
        public static string GetString(JObject arguments, string propertyName)
        {
            if (arguments == null || string.IsNullOrWhiteSpace(propertyName))
            {
                return string.Empty;
            }

            JToken token = arguments[propertyName];
            if (token == null || token.Type == JTokenType.Null)
            {
                return string.Empty;
            }
            if (token.Type == JTokenType.String)
            {
                return token.Value<string>() ?? string.Empty;
            }
            return token.ToString();
        }

        public static string GetTrimmedString(JObject arguments, string propertyName)
        {
            return GetString(arguments, propertyName).Trim();
        }

        public static bool GetBool(JObject arguments, string propertyName, bool defaultValue)
        {
            if (arguments == null || string.IsNullOrWhiteSpace(propertyName))
            {
                return defaultValue;
            }

            JToken token = arguments[propertyName];
            if (token == null || token.Type == JTokenType.Null)
            {
                return defaultValue;
            }
            try
            {
                return token.Value<bool>();
            }
            catch
            {
                return defaultValue;
            }
        }

        /// <summary>规范化应用名。返回 auto|excel|word|ppt|all；非法值返回空字符串。</summary>
        public static string NormalizeApp(string rawValue, bool allowAll)
        {
            string normalized = (rawValue ?? string.Empty).Trim().ToLowerInvariant();
            if (normalized.Length == 0 || normalized == "auto")
            {
                return "auto";
            }
            if (normalized == "excel" || normalized == "word" || normalized == "ppt")
            {
                return normalized;
            }
            if (allowAll && normalized == "all")
            {
                return "all";
            }
            return string.Empty;
        }

        /// <summary>
        /// 把用户输入解析成绝对路径：纯文件名/安全相对子路径从工作目录解析，绝对路径原样使用。
        /// 解析失败时返回空字符串并给出中文错误。
        /// </summary>
        public static string NormalizeFilePath(string rawPath, out string error)
        {
            string fullPath;
            if (!WorkspacePathResolver.TryResolve(rawPath, out fullPath, out error))
            {
                return string.Empty;
            }
            return fullPath;
        }

        /// <summary>判断 COM 返回的 FullName 是否代表磁盘上已有路径（未保存文档通常只有 Book1）。</summary>
        public static bool HasDiskPath(string fullName)
        {
            if (string.IsNullOrWhiteSpace(fullName))
            {
                return false;
            }
            try
            {
                return Path.IsPathRooted(fullName);
            }
            catch
            {
                return false;
            }
        }

        public static string SafeFileName(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                return string.Empty;
            }
            try
            {
                return Path.GetFileName(path.Trim());
            }
            catch
            {
                return path.Trim();
            }
        }

        public static string GetExtension(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                return string.Empty;
            }
            try
            {
                return Path.GetExtension(path).ToLowerInvariant();
            }
            catch
            {
                return string.Empty;
            }
        }
    }
}
