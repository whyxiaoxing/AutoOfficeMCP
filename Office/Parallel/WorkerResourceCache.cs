using System;
using System.Collections.Generic;
using System.IO;
using Excel = Microsoft.Office.Interop.Excel;
using Word = Microsoft.Office.Interop.Word;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace Office.Parallel
{
    /// <summary>
    /// worker 进程级资源缓存（2026-12-02 改造）：Application 与已打开文档跟随**进程生命周期**。
    ///
    /// 设计依据（用户裁定）：文档应随 worker 存活，worker 结束/崩溃/文件不可读时自然释放；
    /// 不需要 server 侧常驻会话。因此：
    /// - 作业结束只保存、不 Close 文档，文档留在本缓存中供同文件后续作业复用；
    /// - worker 空闲超时（worker.idleTimeoutSec）、收到 shutdown、或池判定失联时才 ReleaseAll；
    /// - worker 崩溃/被强杀时进程消失，文档句柄随进程释放，自建 Office 进程由池的 Exited 回调清理。
    /// 磁盘快照用于检测外部改动：文件被外部修改或删除即视为缓存失效，按需重开。
    /// </summary>
    internal static class WorkerResourceCache
    {
        private static readonly object Sync = new object();
        private static readonly Dictionary<string, CachedDocument> Documents =
            new Dictionary<string, CachedDocument>(StringComparer.OrdinalIgnoreCase);

        private static Excel.Application _excel;
        private static Word.Application _word;
        private static PowerPointApplicationLease _pptLease;
        private static bool _excelOwned;
        private static bool _wordOwned;
        private static int _excelPid;
        private static int _wordPid;
        private static int _pptPid;

        // ------------------------------------------------------------------
        // Application
        // ------------------------------------------------------------------

        public static Excel.Application GetExcel(out bool owned, out int pid)
        {
            lock (Sync)
            {
                owned = _excelOwned;
                pid = _excelPid;
                return _excel;
            }
        }

        public static void SetExcel(Excel.Application application, bool owned, int pid)
        {
            lock (Sync)
            {
                _excel = application;
                _excelOwned = owned;
                _excelPid = pid;
            }
        }

        public static Word.Application GetWord(out bool owned, out int pid)
        {
            lock (Sync)
            {
                owned = _wordOwned;
                pid = _wordPid;
                return _word;
            }
        }

        public static void SetWord(Word.Application application, bool owned, int pid)
        {
            lock (Sync)
            {
                _word = application;
                _wordOwned = owned;
                _wordPid = pid;
            }
        }

        public static PowerPointApplicationLease GetPowerPointLease(out bool owned, out int pid)
        {
            lock (Sync)
            {
                owned = _pptLease != null && _pptLease.Owned;
                pid = _pptPid;
                return _pptLease;
            }
        }

        public static void SetPowerPointLease(PowerPointApplicationLease lease, int pid)
        {
            lock (Sync)
            {
                _pptLease = lease;
                _pptPid = pid;
            }
        }

        // ------------------------------------------------------------------
        // 文档
        // ------------------------------------------------------------------

        /// <summary>命中可用缓存：同文件、磁盘未被外部改动、且只读语义满足本次需要。</summary>
        public static bool TryGetDocument(
            string appType,
            string filePath,
            bool needWritable,
            out CachedDocument cached)
        {
            cached = null;
            lock (Sync)
            {
                CachedDocument candidate;
                if (!Documents.TryGetValue(Key(appType, filePath), out candidate) || candidate == null)
                {
                    return false;
                }
                if (needWritable && candidate.ReadOnly)
                {
                    // 缓存是只读文档，本次需要可写：交给调用方关闭后重开。
                    return false;
                }
                if (candidate.IsStaleOnDisk())
                {
                    return false;
                }
                cached = candidate;
                return true;
            }
        }

        /// <summary>登记已打开文档（替换同键旧项，旧项的关闭由调用方负责）。</summary>
        public static void PutDocument(string appType, string filePath, CachedDocument document)
        {
            if (document == null)
            {
                return;
            }
            lock (Sync)
            {
                Documents[Key(appType, filePath)] = document;
            }
        }

        /// <summary>取出并移除缓存项（调用方负责关闭其 COM 文档）。</summary>
        public static CachedDocument TakeDocument(string appType, string filePath)
        {
            lock (Sync)
            {
                string key = Key(appType, filePath);
                CachedDocument cached;
                if (!Documents.TryGetValue(key, out cached))
                {
                    return null;
                }
                Documents.Remove(key);
                return cached;
            }
        }

        /// <summary>保存后刷新磁盘快照，避免把自己刚写入的变化误判为外部改动。</summary>
        public static void RefreshDiskStamp(CachedDocument document)
        {
            if (document == null)
            {
                return;
            }
            document.CaptureDiskStamp();
        }

        /// <summary>按应用与路径刷新快照（保存成功后调用）。</summary>
        public static void RefreshDiskStamp(string appType, string filePath)
        {
            lock (Sync)
            {
                CachedDocument cached;
                if (Documents.TryGetValue(Key(appType, filePath), out cached) && cached != null)
                {
                    cached.CaptureDiskStamp();
                }
            }
        }

        /// <summary>取出全部缓存文档（worker 退出时统一关闭）。</summary>
        public static List<CachedDocument> TakeAllDocuments()
        {
            lock (Sync)
            {
                List<CachedDocument> all = new List<CachedDocument>(Documents.Values);
                Documents.Clear();
                return all;
            }
        }

        /// <summary>取出 Application 供退出时释放，并清空缓存（重复调用安全）。</summary>
        public static void TakeApplications(
            out Excel.Application excel,
            out bool excelOwned,
            out int excelPid,
            out Word.Application word,
            out bool wordOwned,
            out int wordPid,
            out PowerPointApplicationLease lease,
            out int pptPid)
        {
            lock (Sync)
            {
                excel = _excel;
                excelOwned = _excelOwned;
                excelPid = _excelPid;
                word = _word;
                wordOwned = _wordOwned;
                wordPid = _wordPid;
                lease = _pptLease;
                pptPid = _pptPid;
                _excel = null;
                _word = null;
                _pptLease = null;
                _excelOwned = false;
                _wordOwned = false;
                _excelPid = 0;
                _wordPid = 0;
                _pptPid = 0;
            }
        }

        public static int DocumentCount
        {
            get
            {
                lock (Sync)
                {
                    return Documents.Count;
                }
            }
        }

        private static string Key(string appType, string filePath)
        {
            return (appType ?? string.Empty) + "|" + (filePath ?? string.Empty);
        }
    }

    /// <summary>worker 缓存中的一个已打开文档及其磁盘快照。</summary>
    internal sealed class CachedDocument
    {
        public string AppType;
        public string FilePath;
        public object Document;
        public bool ReadOnly;
        public long LengthAtOpen;
        public DateTime LastWriteUtcAtOpen;

        public CachedDocument(string appType, string filePath, object document, bool readOnly)
        {
            AppType = appType;
            FilePath = filePath;
            Document = document;
            ReadOnly = readOnly;
            CaptureDiskStamp();
        }

        public void CaptureDiskStamp()
        {
            try
            {
                FileInfo info = new FileInfo(FilePath);
                LengthAtOpen = info.Exists ? info.Length : 0;
                LastWriteUtcAtOpen = info.Exists ? info.LastWriteTimeUtc : DateTime.MinValue;
            }
            catch (Exception)
            {
                LengthAtOpen = 0;
                LastWriteUtcAtOpen = DateTime.MinValue;
            }
        }

        /// <summary>文件被外部修改或删除 → 缓存失效，必须关闭重开。</summary>
        public bool IsStaleOnDisk()
        {
            try
            {
                FileInfo info = new FileInfo(FilePath);
                if (!info.Exists)
                {
                    return true;
                }
                if (info.Length != LengthAtOpen)
                {
                    return true;
                }
                return Math.Abs((info.LastWriteTimeUtc - LastWriteUtcAtOpen).TotalSeconds) > 0.5;
            }
            catch (Exception)
            {
                return true;
            }
        }
    }
}
