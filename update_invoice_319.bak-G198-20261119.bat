@echo off
echo Updating InvoiceRecord ID 319 - CATENSYS China 06/2026...
curl -s -X PATCH "http://localhost:8000/api/invoices/319" ^
  -H "Content-Type: application/json" ^
  -d "{\"order_nr\": \"90009701\", \"invoice_nr\": \"90009701\", \"status\": \"erstellt\"}"
echo.
echo Done. Press any key to close.
pause
