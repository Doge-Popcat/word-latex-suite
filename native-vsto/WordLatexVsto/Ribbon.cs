using Microsoft.Office.Core;
using Microsoft.Office.Tools.Ribbon;

namespace WordLatexVsto
{
    public class Ribbon : IRibbonExtensibility, IRibbonExtension
    {
        private readonly ThisAddIn addin;

        public Ribbon(ThisAddIn addin)
        {
            this.addin = addin;
        }

        public object ExtensionBase { get { return this; } }

        public void Dispose() { }

        public string GetCustomUI(string ribbonId)
        {
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <tab idMso=""TabHome"">
        <group id=""LaTeXSuiteGroup"" label=""LaTeX Suite"">
          <button id=""LaTeXOpenPane"" label=""公式输入"" size=""large"" onAction=""OnOpenPane"" screentip=""打开 LaTeX 公式输入面板""/>
          <button id=""LaTeXConvertSelection"" label=""转换选中"" onAction=""OnConvertSelection"" screentip=""把选中的 LaTeX 文本转换为 Word 公式""/>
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

