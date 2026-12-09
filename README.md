# Ever Freeze — INR Amount-in-Words Excel Add-in

A VBA-free Excel custom function and keyboard shortcut for Indian Rupees. Conversion runs locally in Excel; invoice amounts are not sent to the hosting site.

Function: `=EVERFREEZE.AMOUNTINWORDS(K35)`

Shortcut: `Ctrl + Shift + Alt + W` (select a blank destination cell, press the shortcut, select the numeric source cell, then choose Insert formula in the task pane).

Output starts with `INR` and ends with `Only`.

The GitHub Pages website is built from the `site/` folder using `.github/workflows/deploy-pages.yml`. In repository Settings → Pages, set Build and deployment Source to **GitHub Actions**.

Install the add-in by downloading `manifest.xml` from this repository and using Excel → Home → Add-ins → More Add-ins → Upload My Add-in. After installation, it is available in copied/new workbooks in that Excel profile.