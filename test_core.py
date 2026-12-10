import openpyxl, core

def chave():
    b = "14261212345678000195550010000001231000000010"[:43]
    r = 11 - sum((ord(c)-48)*(2+i%8) for i,c in enumerate(reversed(b)))%11
    return b + str(0 if r>=10 else r)

def test_tres_modos_backup_excel(tmp_path):
    db,cfg = core.setup(tmp_path); k = chave()
    xml = tmp_path/"n.xml"
    xml.write_text(f'<nfeProc><NFe><infNFe Id="NFe{k}"><ide><nNF>123</nNF><dhEmi>2026-12-01T10:00:00</dhEmi></ide>'
      '<dest><CNPJ>11222333000181</CNPJ><xNome>Cliente A</xNome></dest><det><prod><xProd>Impressora HP - Série BRBSS860Q0</xProd>'
      '<qCom>1</qCom></prod></det><total><ICMSTot><vNF>100.00</vNF></ICMSTot></total></infNFe></NFe>'
      '<protNFe><infProt><cStat>100</cStat></infProt></protNFe></nfeProc>', "utf-8")
    row = {"chave":k,"cnpj":"11.222.333/0001-81","serie":"BRBSS860Q0","valor":"100,00"}
    m = {x:x for x in row}
    st = lambda *a: core.run(db,cfg,*a,base=tmp_path)[0][1]
    assert core.valid_key(k)
    assert st([row],m,[xml],[]) == "APROVADA"
    assert st([row],m,[xml],[xml]) == "APROVADA"
    assert st([],{},[xml],[xml]) == "APROVADA"
    assert st([{**row,"valor":"99"}],m,[xml],[]) == "DIVERGÊNCIA DE VALOR"
    assert st([row],m,[],[]) == "DOCUMENTO INDISPONÍVEL"
    assert core.export(db,tmp_path).exists() and core.backup(db,tmp_path).exists()

def test_importacao_e_obsolescencia(tmp_path):
    db,cfg = core.setup(tmp_path); k = chave()
    (tmp_path/"entrada"/"download_notas"/"a.xml").write_text(f'<NFe><infNFe Id="NFe{k}"><ide><nNF>5</nNF>'
      '<dhEmi>2020-01-01</dhEmi></ide><dest><xNome>B</xNome></dest></infNFe></NFe>', "utf-8")
    assert core.import_folder(db,cfg,tmp_path) == 1 and core.import_folder(db,cfg,tmp_path) == 0
    assert core.prazo("2020-01-01",cfg) == "OBSOLETA"
