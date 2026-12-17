# Update data SEA
1. Drive: "SEA Cash Management Report" (id 1k7xK04fNmR4oAZ_uaQY9yXX1si0jaXyoXYtGNMQo0bA) -> download_file_content exportMimeType application/vnd.oasis.opendocument.spreadsheet (_save_result_to_file) -> `soffice --headless --convert-to xlsx`.
2. `python3 -I tools/update_data.py sea.xlsx index.html` (omzet, saldo, cash projection, cashflow).
3. Validasi: `<script`=20, `<iframe`=0, node --check tiap script inline, jsdom tanpa NaN/Invalid Date.
4. Commit hanya index.html, `git -c push.negotiate=true push origin HEAD:main`.
Tidak otomatis: schedule (data_schedule1 sering #ERROR!), AR "Data Piutang SEA (Resume) 2026" (1PtfuQrttjOKg-lpCOTa7D5Nz0S6FB2qoEqOJEWJUhlM) & SO "2018-2023_SO_Related_SEA" (1qn91WvD2fRivcxnbEfhneOIdLQnDazfM7TdbBG5OZGo): terlalu besar utk ekspor Drive -> butuh upload CSV manual. P&L/LPK/budget: refresh manual bila berubah.
