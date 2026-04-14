using System;
using Microsoft.Office.Interop.Excel;

namespace ExcelCopilotAI
{
    public static class SpotlightManager
    {
        private static Application _excelApp;
        private static bool _isEnabled = true;

        public static bool IsEnabled
        {
            get => _isEnabled;
            set => _isEnabled = value;
        }

        public static void Initialize(Application excelApp)
        {
            _excelApp = excelApp;
        }
    }
}