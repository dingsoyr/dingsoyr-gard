Først last over Kjelder.xlsx frå Windows ved å køyre t.d.
scp '.\Dingsøyr gard\Kjelder.xlsx' difi@dev-drupal9.difi.local:/home/difi/dingsoyrimages/.


For å køyre programmet:
sudo apt install python3-pandas python3-requests python3-openpyxl python3-tqdm

python3 last_ned_bilde_fra_excel.py --input Kjelder.xlsx --utdir ./bilder


FOr å lage dokument med bilder i:
sudo apt install python3-docx python3-pandas python3-openpyxl

python3 lag_word_med_bilde.py   --input Kjelder.xlsx   --ark Sheet1   --bildekatalog ./bilder   --utdocx ./rapport.docx
