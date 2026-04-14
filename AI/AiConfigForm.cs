using System;
using System.Drawing;
using System.Windows.Forms;

namespace ExcelCopilotAI.AI
{
    public sealed class AiConfigForm : Form
    {
        private TextBox _txtBaseUrl;
        private TextBox _txtModel;
        private TextBox _txtApiKey;
        private CheckBox _chkStream;
        private Label _lblStatus;

        public AiConfigForm()
        {
            Text = "AI 配置";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(560, 280);

            var lbl1 = new Label { Text = "BaseUrl（OpenAI兼容）", AutoSize = true, Location = new Point(18, 20) };
            _txtBaseUrl = new TextBox { Location = new Point(18, 44), Width = 520 };

            var lbl2 = new Label { Text = "Model", AutoSize = true, Location = new Point(18, 82) };
            _txtModel = new TextBox { Location = new Point(18, 106), Width = 520 };

            var lbl3 = new Label { Text = "ApiKey（仅本机加密保存，不会同步到前端）", AutoSize = true, Location = new Point(18, 144) };
            _txtApiKey = new TextBox { Location = new Point(18, 168), Width = 520, UseSystemPasswordChar = true };

            _chkStream = new CheckBox { Text = "默认启用流式输出", AutoSize = true, Location = new Point(18, 204) };
            _lblStatus = new Label { Text = "", AutoSize = true, ForeColor = Color.Gray, Location = new Point(18, 232) };

            var btnSave = new Button { Text = "保存", Location = new Point(382, 232), Width = 75 };
            var btnCancel = new Button { Text = "取消", Location = new Point(463, 232), Width = 75 };
            btnCancel.Click += (_, __) => Close();
            btnSave.Click += (_, __) => Save();

            Controls.AddRange(new Control[] { lbl1, _txtBaseUrl, lbl2, _txtModel, lbl3, _txtApiKey, _chkStream, _lblStatus, btnSave, btnCancel });

            Load += (_, __) => LoadSettings();
        }

        private void LoadSettings()
        {
            var s = AiSettingsService.Load();
            _txtBaseUrl.Text = s.BaseUrl;
            _txtModel.Text = s.Model;
            _txtApiKey.Text = s.ApiKey;
            _chkStream.Checked = s.StreamDefault;
            _lblStatus.Text = string.IsNullOrWhiteSpace(s.ApiKey) ? "当前状态：未配置ApiKey" : "当前状态：已配置ApiKey";
        }

        private void Save()
        {
            var s = new AiSettings
            {
                BaseUrl = _txtBaseUrl.Text?.Trim() ?? "",
                Model = _txtModel.Text?.Trim() ?? "",
                ApiKey = _txtApiKey.Text?.Trim() ?? "",
                StreamDefault = _chkStream.Checked
            };

            AiSettingsService.Save(s);
            _lblStatus.Text = string.IsNullOrWhiteSpace(s.ApiKey) ? "已保存（未配置ApiKey）" : "已保存（已配置ApiKey）";
        }
    }
}