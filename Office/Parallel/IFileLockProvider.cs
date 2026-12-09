using System;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace Office.Parallel
{
    /// <summary>文件锁抽象：基于锁文件的跨进程互斥。</summary>
    internal interface IFileLockProvider
    {
        Task<IDisposable> AcquireAsync(string normalizedPath, string displayPath, TimeSpan timeout);

        JArray DescribeLocks();

        int Count { get; }
    }
}
