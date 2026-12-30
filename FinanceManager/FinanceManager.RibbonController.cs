namespace SKSB_App.FinanceManager;

using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;
using ExcelDna.Integration;

[ComVisible(true)]
public class RibbonController : ExcelRibbon
{
    public override string GetCustomUI(string ribbonId) => @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>
  <ribbon>
    <tabs>
      <tab id='tabFinanceManager' label='Finance Manager'>
        <group id='grpPreviewMode' label='Preview Mode'>
          <button id='btnAboutPreview' label='About Preview' size='large' imageMso='Info'
                  onAction='OnAboutPreview'
                  screentip='About Preview'
                  supertip='Read-only preview of the Finance Manager. No data is saved.' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

    public void OnAboutPreview(IRibbonControl control) =>
        MessageBox.Show(
            "Finance Manager is a read-only preview.\nNo data is loaded or saved.\nProduction cutover from the legacy accounting system: 2027-04-01.",
            "Finance Manager - About Preview",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
}
