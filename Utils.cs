using System;
using System.Windows.Forms;
using System.Drawing;

namespace ExcelCopilotAI
{
    public static class Utils
    {
        private static DateTime _lastDoEventsUtc = DateTime.MinValue;

        public static string GetTimestampSuffix()
        {
            return DateTime.Now.ToString("yyyyMMdd_HHmmss");
        }

        public static string GetNewFileName(string originalPath)
        {
            string directory = System.IO.Path.GetDirectoryName(originalPath);
            string fileName = System.IO.Path.GetFileNameWithoutExtension(originalPath);
            string extension = System.IO.Path.GetExtension(originalPath);

            string newFileName = fileName + "_" + GetTimestampSuffix() + extension;
            string newPath = System.IO.Path.Combine(directory, newFileName);

            int counter = 1;
            while (System.IO.File.Exists(newPath))
            {
                newFileName = fileName + "_" + GetTimestampSuffix() + "_" + counter + extension;
                newPath = System.IO.Path.Combine(directory, newFileName);
                counter++;
            }

            return newPath;
        }

        /// <summary>
        /// 显示置顶的MessageBox
        /// </summary>
        public static DialogResult ShowTopMostMessageBox(string text, string caption, MessageBoxButtons buttons = MessageBoxButtons.OK, MessageBoxIcon icon = MessageBoxIcon.Information)
        {
            Form topMostForm = new Form
            {
                TopMost = true,
                ShowInTaskbar = false,
                Size = new Size(1, 1),
                StartPosition = FormStartPosition.Manual,
                Location = new Point(-1000, -1000)
            };
topMostForm.Show();
            topMostForm.Focus();

            DialogResult result;
            try
            {
                // 显示MessageBox，指定topMostForm作为所有者
                result = MessageBox.Show(topMostForm, text, caption, buttons, icon);
            }
            finally
            {
                topMostForm.Close();
                topMostForm.Dispose();
            }

            return result;
        }

        /// <summary>
        /// 限流版 DoEvents，避免在大循环中频繁调用导致性能下降与重入风险。
        /// </summary>
        public static void DoEventsThrottled(int minIntervalMs = 200)
        {
            var now = DateTime.UtcNow;
            if ((now - _lastDoEventsUtc).TotalMilliseconds < minIntervalMs)
            {
                return;
            }

            _lastDoEventsUtc = now;
            Application.DoEvents();
        }
    }
}
