using Microsoft.Office.Core;

namespace WordLatexVsto
{
    public class Ribbon : IRibbonExtensibility
    {
        private readonly ThisAddIn addin;

        public Ribbon(ThisAddIn addin)
        {
            this.addin = addin;
        }

        public string GetCustomUI(string ribbonId)
        {
            ThisAddIn.LogRibbon("GetCustomUI " + ribbonId);
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <tab id=""LaTeXSuiteTab"" label=""LaTeX Suite"">
        <group id=""LaTeXSuiteGroup"" label=""公式"">
          <button id=""LaTeXOpenPane"" label=""公式输入"" size=""large"" onAction=""OnOpenPane"" />
          <button id=""LaTeXConvertSelection"" label=""转换选中"" onAction=""OnConvertSelection"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnOpenPane(IRibbonControl control) { addin.OpenPaneManual(); }
        public void OnConvertSelection(IRibbonControl control) { addin.ConvertSelectionToMath(); }
    }
}
