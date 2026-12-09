using System;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;

namespace PptAgentVsto
{
    /// <summary>功能区：只放一个开关按钮，面板才是主界面。</summary>
    [ComVisible(true)]
    public class Ribbon : Office.IRibbonExtensibility
    {
        public string GetCustomUI(string ribbonID)
        {
            ThisAddIn.Log("GetCustomUI called: " + ribbonID);
            return @"
<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <tab id=""PptAgentTab"" label=""PPT Agent"">
        <group id=""PptAgentGroup"" label=""AI 侧边栏"">
          <button id=""btnToggle"" label=""打开/关闭侧边栏"" size=""large""
                  onAction=""OnTogglePane""
                  screentip=""在右侧任务窗格里用自然语言修改当前演示文稿"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnTogglePane(Office.IRibbonControl control)
        {
            Globals.ThisAddIn.TogglePane();
        }
    }
}
