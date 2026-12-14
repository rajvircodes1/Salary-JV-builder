# Salary JV builder

Turns monthly pay registers into Bulk JV upload files, tagged with ClientContract, CostCenter and CostCenter2 from the employee report.

Everything runs in the browser. Pay registers and the employee report are read on the user's PC and are never sent anywhere.

## Files

| File | What it is |
| --- | --- |
| `index.html` | The page (layout and screen logic) |
| `core.js` | Tagging rules, JV groups, JV builder and Excel writer |
| `dims.json` | Valid ClientContract / CostCenter / CostCenter2 values |
| `seed_costname.json` | COSTNAME → CostCenter / CostCenter2 starting map |

The employee report is **not** stored in this repo. Upload it on the page (step 1); the browser keeps it until a newer one is uploaded.

## Using it

1. Upload the employee report (only when there is a new one).
2. Upload the pay registers (main and off-cycle; several at once is fine).
3. Fix anything listed under "Needs a cost centre" or "Please check".
4. Download one Bulk JV file per group.

## Where fixes are saved

On GitHub Pages, fixes, settings and the run log are saved **in the user's browser only**. Another PC or browser starts from the defaults. Use Settings to check group codes and accounts on a new PC.

## Updating

Edit the files, commit and push to `main`. GitHub Pages redeploys in about a minute. Hard-refresh the page (Ctrl+F5) to see the change.
