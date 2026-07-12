import win32com.client, operator, sys, csv, os
import datetime as dt

from bs4 import BeautifulSoup
from tqdm.auto import tqdm
from pprint import pformat
from glob import glob

EXCEL_DATE_OFFSET = 693594

os.makedirs("OUT", exist_ok=True)

OUT_FILE_REPORT = os.path.join("OUT", "OLD_REPORT.CSV")
OUT_FILE_CHANGE = os.path.join("OUT", "OLD_CHANGE.CSV")

file_stream = tqdm(glob(os.path.join("OLD", "*.msg")), leave=True, desc="Processing file")
outlook     = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

def makelist(table):
  result = []
  allrows = table.findAll('tr')
  for row in allrows:
    result.append([])
    allcols = row.findAll('td')
    for col in allcols[:-1]:
      thestrings = [s.strip() for s in col.findAll(text=True)]
      thetext = ''.join(thestrings)
      result[-1].append(thetext)
  return result

def sort_by_date(l: list, date: int):
    for i in l:
        if i[6] == date:
            yield i

with open(OUT_FILE_REPORT, 'w', newline='', encoding='utf-8') as csvfile:
    out = csv.writer(csvfile, delimiter=';', quotechar='"')
    tables = []
    for file in file_stream:
        # tqdm.write(f"From {file}:")
        mail = outlook.OpenSharedItem(os.path.abspath(file))
        body = mail.HTMLBody
        soup = BeautifulSoup(body, features="lxml")
        raw_tables = soup.find_all('table')
        for raw_table in raw_tables:
            these = makelist(raw_table)
            those = list(item for item in these if item)
            
            found = False
            tushe = []
            for item in those:
                if item[0] == "AJV-LYNC":
                    found = True
                elif item[0].startswith("Si ya no"):
                    found = False
                if found:
                    tushe.append(item+[mail.SentOn.toordinal()-EXCEL_DATE_OFFSET])
            if len(these[0]):
                tables.extend(tushe)
    tables = sorted(tables, key=operator.itemgetter(6))
    out.writerows(tables)
    # tqdm.write(pformat(tables))

servers = set()
states = set()

for row in tables:
    if row[0]:
        servers.add(row[0])
        states.add(row[5])

dates = dict((row[6], dict((server, None) for server in servers)) for row in tables)

for row in tqdm(tables, leave=False, desc=f"Grouping rows"):
    if row[0] and row[6] and row[5]:
        dates[row[6]][row[0]] = row[5]

for dk in tqdm(list(dates.keys()), leave=False, desc=f"Cleanning dates"):
    for k in list(dates[dk].keys()):
        if not dates[dk][k]:
           dates[dk][k] = "Missing"
    if not dates[dk]:
        del dates[dk]

pending       = list()
server_state  = dict((server, 0) for server in servers)
for date, rows in tqdm(sorted(list(dates.items()), key=operator.itemgetter(0)), desc="Processing dates", leave=True):
    for server, state in rows.items():
        if (state == "Completed"):
            server_state[server] = date
        else:
            pending.append([date, server, "", "", "", "", ("En estado " + state), server_state.get(server, -1)])

with open(OUT_FILE_CHANGE, 'w', newline='', encoding='utf-8') as csvfile:
    out = csv.writer(csvfile, delimiter=';', quotechar='"')
    out.writerow(["Fecha", "Servidor BD", "Criticidad", "SO", "Servicio", "Ubicación de Estado", "Observacion", "Fecha de Ultimo Backup"])
    out.writerows(pending)
