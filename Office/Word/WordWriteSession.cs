using System;
using Word = Microsoft.Office.Interop.Word;

namespace Office.WordTools
{
    /// <summary>
    /// 一次 Word 写入的 COM 纪律外壳：ScreenUpdating=false / DisplayAlerts=wdAlertsNone，
    /// 并在 Dispose 时恢复；不持有 Application，不提供撤销记录。
    /// </summary>
    internal sealed class WordWriteSession : IDisposable
    {
        private Word.Application _application;
        private bool _screenUpdatingCaptured;
        private bool _screenUpdatingOriginal;
        private bool _displayAlertsCaptured;
        private Word.WdAlertLevel _displayAlertsOriginal;

        private WordWriteSession(Word.Application application)
        {
            _application = application;
        }

        public static WordWriteSession Start(Word.Application application)
        {
            if (application == null)
            {
                throw new OfficeComException(OfficeErrorCode.APP_NOT_RUNNING, "Word 应用不可用，无法开始写入。");
            }

            WordWriteSession session = new WordWriteSession(application);
            session.ApplyTemporarySettings();
            return session;
        }

        public void Dispose()
        {
            if (_application == null)
            {
                return;
            }

            RestoreTemporarySettings();
            _application = null;
        }

        private void ApplyTemporarySettings()
        {
            try
            {
                _screenUpdatingOriginal = _application.ScreenUpdating;
                _screenUpdatingCaptured = true;
                _application.ScreenUpdating = false;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[word] 关闭 ScreenUpdating 失败：" + ex.Message);
            }

            try
            {
                _displayAlertsOriginal = _application.DisplayAlerts;
                _displayAlertsCaptured = true;
                _application.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[word] 关闭 DisplayAlerts 失败：" + ex.Message);
            }
        }

        private void RestoreTemporarySettings()
        {
            if (_displayAlertsCaptured)
            {
                try
                {
                    _application.DisplayAlerts = _displayAlertsOriginal;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[word] 恢复 DisplayAlerts 失败：" + ex.Message);
                }
            }

            if (_screenUpdatingCaptured)
            {
                try
                {
                    _application.ScreenUpdating = _screenUpdatingOriginal;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[word] 恢复 ScreenUpdating 失败：" + ex.Message);
                }
            }
        }
    }
}
