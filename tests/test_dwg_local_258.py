"""TASK-258 — DWG convertido no navegador (LibreDWG/WebAssembly em Web Worker): sem CloudConvert, sem chave, sem internet.
O CloudConvert fica como reserva. Aqui: o motor embarcado inicializa e responde (código de erro num DWG inválido), os módulos JS, as rotas,
a ligação nos dois pontos de envio (Leitor e Resumo) e a licença GPL junto do motor."""
import gzip
import json
import os
import shutil
import subprocess

import pytest
from fastapi.testclient import TestClient

import config

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STATIC = config.STATIC_DIR
VENDOR = os.path.join(STATIC, "vendor", "libredwg")
NODE = shutil.which("node")


def _ler(*p):
    with open(os.path.join(STATIC, *p), encoding="utf-8") as f:
        return f.read()


def test_motor_embarcado_e_licenca_gpl_juntos():
    assert gzip.decompress(open(os.path.join(VENDOR, "libredwg-web.wasm.gz"), "rb").read())[:4] == b"\0asm"
    lic = open(os.path.join(VENDOR, "LICENCA-LibreDWG.txt"), encoding="utf-8").read()
    assert "GNU LibreDWG" in lic and "GPL-3.0-or-later" in lic and "GNU GENERAL PUBLIC LICENSE" in lic
    leia = open(os.path.join(VENDOR, "LEIA-ME.txt"), encoding="utf-8").read()
    assert "mlightcad/libredwg-web" in leia and "componente separado" in leia
    assert "GPL-3.0-or-later" in _ler("vendor", "libredwg", "libredwg-web.js")[:400]


@pytest.mark.skipif(not NODE, reason="node indisponível")
def test_motor_inicializa_e_recusa_dwg_invalido(tmp_path):
    glue = tmp_path / "glue.cjs"
    glue.write_text(_ler("vendor", "libredwg", "libredwg-web.js") + "\nmodule.exports = createModule;\n", encoding="utf-8")
    script = """
globalThis.location = { href: 'file:///tmp/x/' };
const createModule = require(process.argv[1]), fs = require('fs'), zlib = require('zlib');
(async () => {
  const m = await createModule({ wasmBinary: zlib.gunzipSync(fs.readFileSync(process.argv[2])), locateFile: n => n, print() {}, printErr() {} });
  m.FS.writeFile('/entrada.dwg', new Uint8Array(Buffer.from('AC1032' + '\\0'.repeat(200))));
  process.stdout.write(JSON.stringify({ dwg_write_dxf: typeof m.dwg_write_dxf, codigo: m.dwg_write_dxf('/entrada.dwg', '/saida.dxf') }));
})().catch(e => { console.error(e); process.exit(1); });
"""
    r = subprocess.run([NODE, "-e", script, str(glue), os.path.join(VENDOR, "libredwg-web.wasm.gz")], capture_output=True, text=True, timeout=120, cwd=str(tmp_path))
    assert r.returncode == 0, r.stderr
    out = json.loads(r.stdout)
    assert out["dwg_write_dxf"] == "function" and out["codigo"] != 0                 # o motor rodou e recusou o que não é um DWG de verdade


@pytest.mark.skipif(not NODE, reason="node indisponível")
def test_modulo_dwg_local_em_node():
    script = """
const D = require(process.argv[1]);
const bytes = s => Uint8Array.from(Buffer.from(s, 'latin1'));
process.stdout.write(JSON.stringify({
  ehDwg: [D.ehDwg('a.DWG'), D.ehDwg('a.dxf'), D.ehDwg('')],
  versao: [D.versaoDoCabecalho(bytes('AC1032xxxx')), D.versaoDoCabecalho(bytes('AC1015')), D.versaoDoCabecalho(bytes('PK\\u0003\\u0004xx')), D.versaoDoCabecalho(bytes('AC10'))],
  suportado: D.suportado(),
  explicar: [D.explicar(null, 'erro do servidor'), D.explicar('motor não iniciou', 'sem chave')]
}));
"""
    r = subprocess.run([NODE, "-e", script, os.path.join(STATIC, "dwg_local.js")], capture_output=True, text=True, check=True)
    js = json.loads(r.stdout)
    assert js["ehDwg"] == [True, False, False] and js["versao"] == ["AC1032", "AC1015", None, None] and js["suportado"] is False       # Node não tem Worker
    assert js["explicar"] == ["erro do servidor", "O conversor DWG local falhou (motor não iniciou) e a reserva também: sem chave"]


def test_modulos_servidos_sem_cache_e_motor_acessivel():
    cli = TestClient(__import__("app").app)
    for f in ("dwg_local.js", "dwg_worker.js"):
        r = cli.get(f"/static/{f}")
        assert r.status_code == 200 and "no-cache" in r.headers.get("cache-control", "").lower(), f
    for f in ("libredwg-web.js", "libredwg-web.wasm.gz", "LICENCA-LibreDWG.txt"):
        assert cli.get(f"/static/vendor/libredwg/{f}").status_code == 200, f


def test_os_dois_pontos_de_envio_usam_o_conversor_local_e_mantem_a_reserva():
    lp, sc = _ler("ler_projeto.js"), _ler("script.js")
    assert "raiz.DwgLocal.preparar(arquivo" in lp and "fd.append('file', prep.arquivo)" in lp and "X-CloudConvert-Key" in lp
    assert "window.DwgLocal.preparar(currentFile" in sc and "formData.append('file', prep.arquivo)" in sc and "X-CloudConvert-Key" in sc
    assert "/static/dwg_local.js" in _ler("index.html") and "/static/dwg_local.js" in _ler("resumo.html")
    w = _ler("dwg_worker.js")
    assert "importScripts('/static/vendor/libredwg/libredwg-web.js')" in w and "dwg_write_dxf" in w and "inicioFalhou" in w


@pytest.mark.skipif(not NODE, reason="node indisponível")
def test_decodificacao_estrita_da_acentuacao_como_no_cadsuite():
    """DWG 2007+ = UTF-8; anteriores = página de código declarada. Byte inválido vira erro (antes ficava «InstalaÃ§Ã£o» em silêncio)."""
    script = """
const D = require(process.argv[1]);
const cab = (v, cp) => '0\\nSECTION\\n2\\nHEADER\\n9\\n$ACADVER\\n1\\nAC' + v + '\\n9\\n$DWGCODEPAGE\\n3\\n' + cp + '\\n0\\nENDSEC\\n';
const quase = (b) => { try { return D.conferirTexto(Buffer.from(b, 'latin1')).codepage; } catch (e) { return 'ERRO:' + !!e.acentuacao; } };
const utf8 = (s) => Buffer.from(s, 'utf8');
const r = {
  utf8_2018: (() => { try { return D.conferirTexto(utf8(cab('1032', 'ANSI_1252') + 'Instalação')).codepage; } catch (e) { return 'ERRO'; } })(),
  utf8_quebrado_2018: (() => { try { return D.conferirTexto(Buffer.concat([utf8(cab('1032', 'ANSI_1252')), Buffer.from([0xe3, 0x20])])).codepage; } catch (e) { return 'ERRO:' + !!e.acentuacao; } })(),
  latin_2000: D.conferirTexto(Buffer.from(cab('1015', 'ANSI_1252') + 'Instala\\xe7\\xe3o', 'latin1')).codepage,
  cirilico_2000: D.conferirTexto(Buffer.from(cab('1015', 'ANSI_1251'), 'latin1')).codepage,
  sem_versao: quase('0\\nEOF\\n')
};
process.stdout.write(JSON.stringify(r));
"""
    r = subprocess.run([NODE, "-e", script, os.path.join(STATIC, "dwg_local.js")], capture_output=True, text=True, check=True)
    js = json.loads(r.stdout)
    assert js == {"utf8_2018": "UTF-8", "utf8_quebrado_2018": "ERRO:true", "latin_2000": "ANSI_1252", "cirilico_2000": "ANSI_1251", "sem_versao": "ERRO:true"}


@pytest.mark.skipif(not NODE, reason="node indisponível")
def test_identifica_o_que_o_arquivo_realmente_e():
    """Um «.dwg» que não é DWG recebe um motivo claro (tamanho e começo do arquivo); DXF com extensão .dwg segue como DXF."""
    script = """
const D = require(process.argv[1]);
const b = s => Uint8Array.from(Buffer.from(s, 'latin1'));
const id = x => D.identificar(x).tipo;
process.stdout.write(JSON.stringify({
  dwg: D.identificar(b('AC1032\\u0000\\u0000')), zip: id(b('PK\\u0003\\u0004abc')), pdf: id(b('%PDF-1.7')), html: id(b('<!DOCTYPE html>')), vazio: id(new Uint8Array(0)),
  dxf: [id(b('  0\\nSECTION\\n  2\\nHEADER\\n')), id(b('0\\r\\nSECTION\\r\\n2\\r\\n')), id(b('999\\ncomentario\\n0\\nSECTION\\n'))],
  outro: id(b('qualquer coisa'))
}));
"""
    r = subprocess.run([NODE, "-e", script, os.path.join(STATIC, "dwg_local.js")], capture_output=True, text=True, check=True)
    js = json.loads(r.stdout)
    assert js["dwg"]["tipo"] == "dwg" and js["dwg"]["versao"] == "AC1032" and js["zip"] == "zip" and js["pdf"] == "pdf" and js["html"] == "html" and js["vazio"] == "vazio"
    assert js["dxf"] == ["dxf", "dxf", "dxf"] and js["outro"] == "desconhecido"
    src = _ler("dwg_local.js")
    assert "começa com «" in src and "bytes" in src and "id.tipo === 'dxf'" in src
