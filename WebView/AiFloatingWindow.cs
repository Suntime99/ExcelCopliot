using System;
using System.Drawing;
using System.Windows.Forms;

namespace ExcelCopilotAI.WebView
{
    /// <summary>
    /// 独立浮动窗口（Modeless）：用于承载 Excel Copilot 界面
    /// </summary>
    public sealed class AiFloatingWindow : Form
    {
        public AiFloatingWindow()
        {
            Text = "Excel Copilot";
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(720, 520);
            Size = new Size(980, 720);

            MinimizeBox = true;
            MaximizeBox = true;
            FormBorderStyle = FormBorderStyle.Sizable;

            var pane = new AiChatPane("index.html")
            {
                Dock = DockStyle.Fill
            };
            Controls.Add(pane);
        }
    }
}
