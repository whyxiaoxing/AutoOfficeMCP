using System;
using System.Runtime.InteropServices;
using Office;
using Excel = Microsoft.Office.Interop.Excel;
using Word = Microsoft.Office.Interop.Word;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace AutoOfficeMCP.Common
{
    /// <summary>
    /// 只附着已运行 Office 实例的访问层。与 OfficeSession 的 GetExcel/GetWord 不同，
    /// 这里绝不自动启动 Office，供 list/activate/save/screenshot 等"不改变应用生命周期"的工具使用。
    ///
    /// 返回的 Application 是调用方独占的 RCW，必须由调用方在 finally 中 ComHelper.Release；
    /// 释放 RCW 不会退出用户正在使用的 Office。
    /// </summary>
    internal static class CommonOfficeAccess
    {
        private const string ExcelProgId = "Excel.Application";
        private const string WordProgId = "Word.Application";
        private const string PowerPointProgId = "PowerPoint.Application";

        public static Excel.Application AttachRunningExcel(out string error)
        {
            error = string.Empty;
            ComHelper.EnsureSta("CommonOfficeAccess.AttachRunningExcel");

            object activeObject = null;
            try
            {
                activeObject = Marshal.GetActiveObject(ExcelProgId);
                Excel.Application application = activeObject as Excel.Application;
                if (application == null)
                {
                    ComHelper.Release(activeObject);
                    error = "已找到运行中的 Excel，但无法转换为强类型 Excel.Application。" +
                            "可能是 WPS 兼容层、权限不一致或 Office 版本不匹配。";
                    return null;
                }
                return application;
            }
            catch (COMException ex)
            {
                ComHelper.Release(activeObject);
                if (ex.HResult == OfficeErrorMapper.MkEUnavailable)
                {
                    error = "Excel 进程未运行。";
                }
                else
                {
                    error = "附着运行中的 Excel 失败：" +
                            OfficeErrorMapper.DescribeException(ex, OfficeApp.Excel);
                }
                return null;
            }
            catch (Exception ex)
            {
                ComHelper.Release(activeObject);
                error = "附着运行中的 Excel 失败：" + ex.Message;
                return null;
            }
        }

        public static Word.Application AttachRunningWord(out string error)
        {
            error = string.Empty;
            ComHelper.EnsureSta("CommonOfficeAccess.AttachRunningWord");

            object activeObject = null;
            try
            {
                activeObject = Marshal.GetActiveObject(WordProgId);
                Word.Application application = activeObject as Word.Application;
                if (application == null)
                {
                    ComHelper.Release(activeObject);
                    error = "已找到运行中的 Word，但无法转换为强类型 Word.Application。" +
                            "可能是 WPS 兼容层、权限不一致或 Office 版本不匹配。";
                    return null;
                }
                return application;
            }
            catch (COMException ex)
            {
                ComHelper.Release(activeObject);
                if (ex.HResult == OfficeErrorMapper.MkEUnavailable)
                {
                    error = "Word 进程未运行。";
                }
                else
                {
                    error = "附着运行中的 Word 失败：" +
                            OfficeErrorMapper.DescribeException(ex, OfficeApp.Word);
                }
                return null;
            }
            catch (Exception ex)
            {
                ComHelper.Release(activeObject);
                error = "附着运行中的 Word 失败：" + ex.Message;
                return null;
            }
        }

        public static PowerPoint.Application AttachRunningPowerPoint(out string error)
        {
            error = string.Empty;
            ComHelper.EnsureSta("CommonOfficeAccess.AttachRunningPowerPoint");

            object activeObject = null;
            try
            {
                activeObject = Marshal.GetActiveObject(PowerPointProgId);
                PowerPoint.Application application = activeObject as PowerPoint.Application;
                if (application == null)
                {
                    ComHelper.Release(activeObject);
                    error = "已找到运行中的 PowerPoint，但无法转换为强类型 PowerPoint.Application。" +
                            "可能是 WPS 兼容层、权限不一致或 Office 版本不匹配。";
                    return null;
                }
                return application;
            }
            catch (COMException ex)
            {
                ComHelper.Release(activeObject);
                if (ex.HResult == OfficeErrorMapper.MkEUnavailable)
                {
                    error = "PowerPoint 进程未运行。";
                }
                else
                {
                    error = "附着运行中的 PowerPoint 失败：" +
                            OfficeErrorMapper.DescribeException(ex, OfficeApp.PowerPoint);
                }
                return null;
            }
            catch (Exception ex)
            {
                ComHelper.Release(activeObject);
                error = "附着运行中的 PowerPoint 失败：" + ex.Message;
                return null;
            }
        }

        /// <summary>应用名（excel/word/ppt）→ 中文显示名。</summary>
        public static string GetDisplayName(string app)
        {
            if (string.Equals(app, "word", StringComparison.OrdinalIgnoreCase))
            {
                return "Word";
            }
            if (string.Equals(app, "ppt", StringComparison.OrdinalIgnoreCase))
            {
                return "PowerPoint";
            }
            return "Excel";
        }
    }
}
