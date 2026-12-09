# Ever Freeze — INR Amount-in-Words Excel Add-in

A VBA-free Excel add-in for Indian Rupees and Paise. Conversion runs locally inside Excel; invoice amounts are not sent to the hosting site.

## Formula

After installing the add-in, enter:

`=EVERFREEZE.AMOUNTINWORDS(K35)`

While typing the formula, click the numeric source cell to insert its reference.

The result starts with **INR** and ends with **Only**.

Examples:
- `125000` → `INR One Lakh Twenty-Five Thousand Rupees Only`
- `125000.50` → `INR One Lakh Twenty-Five Thousand Rupees and Fifty Paise Only`

## Ribbon workflow

1. Select the blank destination cell (for example K37).
2. Click **Amount in Words** in the Home ribbon under the Ever Freeze group.
3. In the task pane, click **Use selected cell as destination**.
4. Select the numeric amount cell (for example K35).
5. Click **Insert formula in destination cell**.

The add-in inserts a live formula and refuses to overwrite a destination cell that already contains data or a formula.

## Hosting

GitHub Pages publishes the `/docs` folder from the `main` branch. In repository **Settings → Pages → Build and deployment**, choose **Deploy from a branch**, then select **main** and **/docs**, and save.

After the site is published, the manifest is available at:

`https://smuh365.github.io/everfreeze-amount-words/manifest.xml`

Install it in Excel through **Home → Add-ins → More Add-ins → Upload My Add-in** (the wording may vary by Excel build). Once installed in one Windows/Office profile, it is available in copied and newly created workbooks opened in that Excel installation. It must be installed separately on another PC or Office profile.

## Shortcut

The add-in declares `Ctrl + Shift + Alt + W` as an optional shortcut enhancement. Excel LTSC 2024 may not expose the required shortcut API, so use the Home ribbon button if the shortcut is not recognized.