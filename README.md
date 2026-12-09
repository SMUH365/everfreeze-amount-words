# Ever Freeze — INR Amount-in-Words Excel Add-in

A VBA-free Excel add-in for Indian Rupees and Paise. Conversion runs locally inside Excel; invoice values are not sent to the hosting site.

## Formula

After installation, enter:

`=EVERFREEZE.AMOUNTINWORDS(K35)`

While typing the formula, click the numeric amount cell to insert its cell reference.

The result always begins with **INR** and ends with **Only**.

Examples:
- `125000` → INR One Lakh Twenty-Five Thousand Rupees Only
- `125000.50` → INR One Lakh Twenty-Five Thousand Rupees and Fifty Paise Only

## Ribbon workflow (works without the custom shortcut)

1. Select the blank destination cell (for example K37).
2. Click **Amount in Words** in the Home ribbon under the Ever Freeze group.
3. In the task pane, click **Use selected cell as destination**.
4. Select the numeric amount cell (for example K35).
5. Click **Insert formula in destination cell**.

The add-in writes a live formula and will not overwrite a destination cell containing a value or formula.

## Keyboard shortcut

The add-in also registers `Ctrl + Shift + Alt + W`. Microsoft does not currently list the KeyboardShortcuts requirement set under the Office 2024 LTSC common-API availability table. If the shortcut is unavailable in your Excel LTSC build, use the ribbon workflow above.

## GitHub Pages hosting

The GitHub Actions workflow deploys the `site/` folder to Pages. In the repository settings, set **Settings → Pages → Build and deployment → Source → GitHub Actions**.

After deployment, download `manifest.xml` from the repository root and sideload it in Excel via **Home → Add-ins → More Add-ins → Upload My Add-in**.

Once installed in one Excel profile, the function and ribbon command can be used in copied and new workbooks opened in that Excel installation. Other PCs or Windows profiles need a separate installation.