# Loco Health Integration — Vercel

## Deploy
1. Upload this folder to a new GitHub repository (or import the folder using Vercel's Git integration).
2. In Vercel, choose **Add New → Project**, import the repository, and deploy. No environment variables are required.
3. Open the deployed URL, select both `.xlsx` files, and click **Start Integration**.

Vercel's Python runtime installs `openpyxl` in the cloud during deployment. Nothing needs to be installed on the user's Windows PC. The app uploads the two workbooks to a server function, processes them with openpyxl, and returns the updated workbook. Temporary files are deleted when the request finishes.

## Included rules
- `SHM_OBSERVATIONS` → `OBSERVATIONS`
- `SHM_SS_GPS_Faults` → `SS & GPS Faults`
- `Faults_Final_CritRep` → `Loco Faults`
- `Rad Tx issues` and `Attention Details` are not edited.
- Loco Faults uses the Date + LOCO ID duplicate rule and inserts into A:F while leaving the adjacent columns G onward in place.

## Limits
Each uploaded workbook is capped at 4 MB in the UI/API. The supplied workbooks are well below this. Vercel Hobby functions currently allow up to 300 seconds with Fluid Compute; check the project runtime settings if your account differs.
