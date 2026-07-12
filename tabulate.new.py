import pprint, glob, csv, os
from tqdm.auto import tqdm
import win32com.client
import datetime as dt
import pathlib as pl
import PyPDF2

os.makedirs("OUT", exist_ok=True)

with open(os.path.join("OUT", "NEW_REPORT.csv"), 'w', encoding="utf-8", newline="") as csvfile:
    out = csv.writer(csvfile, delimiter=';', quotechar='"')
    
    out.writerow(["DATE", "SERVER DB", "STATE"])

    for file in tqdm(glob.glob(os.path.join("NEW", "*.msg")), leave=True, desc="Extracting files"):
        file = os.path.abspath(file)

        if not os.path.exists(file+'.pdf'):
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        
            msg = outlook.OpenSharedItem(file)        
            att = msg.Attachments
        
            for i in tqdm(att, desc="Extracting PDFs", leave=False):
                i.SaveAsFile(file + ".pdf")

    for att in glob.glob(os.path.join("NEW", "*.pdf")):
        pdf = PyPDF2.PdfReader(att)

        text = pdf.getPage(pdf.getNumPages() - 1).extractText()

        if not ("No se han encontrado bases de datos no protegidas" in text):
            tme = dt.datetime.fromtimestamp(pl.Path(att).stat().st_ctime)

            stt = [tme.date().isoformat(), text[text.find("aplicación") + 11 :].split()[1], "Failed"]

            tqdm.write(stt[0] + ": " + stt[1] + " " + stt[2] + "!")
            tqdm.write(text[text.find("Total unprotected DBs: ")-23:])

            out.writerow(stt)
            
            try:
                os.system(f'"{att}"')
            except Exception as e:
                tqdm.write(pprint.pformat(e))
