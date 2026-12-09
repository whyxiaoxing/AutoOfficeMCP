using System;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace Office
{
    /// <summary>
    /// Office 进程**探测**工具（2026-12-02 裁定：MCP 绝不主动结束 Office 进程）。
    /// 只提供窗口句柄→PID、按进程名快照、快照差集，用于实例归属判定与状态展示。
    /// 任何 Kill / Terminate 能力都已移除：worker 启停路径上无法可靠区分
    /// "worker 自建实例"与"用户此刻正打开的 PowerPoint"，主动结束会误杀用户文档。
    /// </summary>
    public static class OfficeOwnedProcess
    {
        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

        /// <summary>窗口句柄 → PID；句柄无效返回 0。用于实例归属判定（只探测，不结束进程）。</summary>
        public static int FromHwnd(int hwnd)
        {
            if (hwnd == 0)
            {
                return 0;
            }
            uint pid;
            GetWindowThreadProcessId(new IntPtr(hwnd), out pid);
            return pid > int.MaxValue ? 0 : (int)pid;
        }

        /// <summary>
        /// 快照指定进程名的全部 PID；用于 new Application() 前后的实例归属判定：
        /// 创建后得到的 PID 不在创建前快照中，才说明本次新建了 Office 实例。
        /// </summary>
        public static int[] SnapshotProcessIds(string processName)
        {
            if (string.IsNullOrWhiteSpace(processName))
            {
                return new int[0];
            }
            try
            {
                Process[] processes = Process.GetProcessesByName(processName.Trim());
                int[] ids = new int[processes.Length];
                int count = 0;
                foreach (Process process in processes)
                {
                    try
                    {
                        ids[count] = process.Id;
                        count++;
                    }
                    finally
                    {
                        process.Dispose();
                    }
                }
                if (count == ids.Length)
                {
                    return ids;
                }
                int[] trimmed = new int[count];
                Array.Copy(ids, trimmed, count);
                return trimmed;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[office-kill] 快照 Office 进程失败：" + processName + "；" + ex.Message);
                return new int[0];
            }
        }

        /// <summary>before 中不存在、且 after 中存在的第一个 PID；找不到返回 0。</summary>
        public static int FindNewProcessId(int[] beforePids, int[] afterPids)
        {
            if (afterPids == null)
            {
                return 0;
            }
            foreach (int afterPid in afterPids)
            {
                bool existed = false;
                if (beforePids != null)
                {
                    foreach (int beforePid in beforePids)
                    {
                        if (beforePid == afterPid)
                        {
                            existed = true;
                            break;
                        }
                    }
                }
                if (!existed)
                {
                    return afterPid;
                }
            }
            return 0;
        }

    }
}
