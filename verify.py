from pathlib import Path
import tempfile, subprocess
import openpyxl
import make_template as m

with tempfile.TemporaryDirectory() as tmp:
    root=Path(tmp)
    (root/'out').mkdir()
    m.build(root/'test.xlsx')
    book=openpyxl.load_workbook(root/'test.xlsx')
    reg=book['REGISTER']
    reg['A8']=reg['A2'].value
    reg['D3']=None
    reg['R2']='DEMO-PG-01'
    book.save(root/'test.xlsx')
    subprocess.run(['soffice','-env:UserInstallation='+ (root/'profile').as_uri(),'--headless','--convert-to','xlsx','--outdir',str(root/'out'),str(root/'test.xlsx')],check=True)
    book=openpyxl.load_workbook(root/'out/test.xlsx',data_only=True)
    for sheet,cells in {
        'REGISTER':{'U2':'DUPLICATE','U8':'DUPLICATE','V3':'Missing supplier','W2':'OVERDUE','X2':'HOLD','X6':'HOLD','N1000':'HTR-00999'},
        'DASHBOARD':{'B3':7,'B4':sum(r[6] for r in m.ROWS),'B5':1,'B23':2,'B24':6,'B25':1,'B26':7,'B27':2},
        'LOOKUP':{'B19':'HTR-00002','B20':'DEMO-COIL-3'},
    }.items():
        for key,expected in cells.items():
            actual=book[sheet][key].value
            assert actual==expected,(sheet,key,actual,expected)
    print('PASS recalculated register, alerts, lookup and dashboard')
