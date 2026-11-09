using System;
using System.Collections.Generic;

namespace AutoOfficeMCP.Common
{
    /// <summary>
    /// T06-Common 的工具名唯一事实源。描述符、CanExecute 与分发表均引用这里的常量，
    /// 避免静态门禁和运行时路由出现"描述符有、执行器不认"的漂移。
    ///
    /// 统一执行模型下，生命周期/撤销/窗口/截图工具无法下沉到 worker，已全部删除；
    /// common 单工具只保留活动 worker 查询 office_list_documents 与批量入口 office_batch。
    /// office_batch_files / office_pool_status 由 Office.Parallel.ParallelToolExecutor 认领，
    /// 不经过 CommonToolExecutor，因此不登记在本类。
    /// </summary>
    internal static class CommonToolNames
    {
        public const string ListDocuments = "office_list_documents";
        public const string Batch = "office_batch";

        // 静态门禁通过这个显式清单读取 Common 工具集合；新增工具必须同时登记在这里。
        private static readonly string[] AllToolNames = new string[]
        {
            ListDocuments,
            Batch
        };

        private static readonly HashSet<string> AllToolNameSet =
            new HashSet<string>(AllToolNames, StringComparer.Ordinal);

        public static int Count
        {
            get { return AllToolNameSet.Count; }
        }

        public static bool Contains(string toolName)
        {
            if (string.IsNullOrWhiteSpace(toolName))
            {
                return false;
            }
            return AllToolNameSet.Contains(toolName.Trim());
        }

        public static string[] GetAllNames()
        {
            string[] names = new string[AllToolNames.Length];
            AllToolNames.CopyTo(names, 0);
            Array.Sort(names, StringComparer.Ordinal);
            return names;
        }
    }
}
