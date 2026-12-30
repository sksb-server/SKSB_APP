namespace SKSB_App.LedgerManager;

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
      <tab id='tabLedgerManager' label='Ledger Manager'>
        <group id='grpPreviewMode' label='Preview Mode'>
          <button id='btnAboutPreview' label='About Preview' size='large' imageMso='Info'
                  onAction='OnAboutPreview'
                  screentip='About Preview'
                  supertip='Read-only preview of the Ledger Manager. No data is saved.' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

    public void OnAboutPreview(IRibbonControl control) =>
        MessageBox.Show(
            "Ledger Manager is a read-only preview.\nNo data is loaded or saved.\nProduction cutover from the legacy accounting system: 2027-04-01.",
            "Ledger Manager - About Preview",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
}
