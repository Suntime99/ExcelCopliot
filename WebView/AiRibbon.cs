using System;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using System.Windows.Forms;

namespace ExcelCopilotAI.WebView
{
    [ComVisible(true)]
    public class AiRibbon : ExcelRibbon
    {
        private IRibbonUI ribbon;

        public override string GetCustomUI(string ribbonId)
        {
            // 将 AI 助手组集成到 Excel 内置的【开始】选项卡末尾
            return @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnLoad'>
  <ribbon>
    <tabs>
      <tab idMso='TabHome'>
        <group id='CopilotAIGroup' label='AI助手' insertAfterMso='GroupEditing'>
          <button id='OpenAiPane' label='AI面板' size='large'
                  imageMso='OutlookGlobe' onAction='OnOpenAiPane' />
          <button id='OpenAiWindow' label='财务分析' size='large'
                  imageMso='QuickAnalysis' onAction='OnOpenAiWindow' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnLoad(IRibbonUI ribbonUI)
        {
            ribbon = ribbonUI;
        }

        public void OnOpenAiPane(IRibbonControl control)
        {
            try
            {
                AiPaneManager.OpenAll();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"打开AI面板失败: {ex.Message}", "错误", 
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void OnOpenAiWindow(IRibbonControl control)
        {
            try
            {
                AiPaneManager.OpenIndependentWindow();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"打开AI窗口失败: {ex.Message}", "错误", 
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}