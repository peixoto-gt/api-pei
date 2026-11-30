"""
app.py — API do gerador de PEI (Flask).

  GET  /saude   -> {"ok": true}                       (sem autenticação; para monitoramento)
  POST /pei     -> arquivo .docx                      (exige "Authorization: Bearer <PEI_API_TOKEN>")

Corpo do POST /pei (JSON), apenas dados do aluno:
  {"aluno": {"nome": "...", "data_nascimento": "2015-04-10", "turma": "3º ano",
             "necessidade_principal": "...", "observacoes": "..."},
   "escola": {"nome": "..."}, "ano_letivo": 2026}

A API não grava nada em disco nem registra o conteúdo das requisições. Configuração por
variáveis de ambiente — veja README.md.
"""
import hmac
import os
import threading
import time
from collections import defaultdict, deque

from flask import Flask, Response, jsonify, request

from gerar_pei import ErroDeValidacao, gerar_pei_docx, nome_do_arquivo, validar_dados

TIPO_DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 64 * 1024  # 64 KB: sobra para os dados de um aluno
app.json.ensure_ascii = False

_trava = threading.Lock()
_acessos = defaultdict(deque)


def _token():
    return os.environ.get('PEI_API_TOKEN', '')


def _limite_por_minuto():
    try:
        return max(1, int(os.environ.get('PEI_API_LIMITE_POR_MINUTO', '30')))
    except ValueError:
        return 30


def _excedeu_limite(ip):
    """Janela deslizante de 60 s por endereço (em memória, por processo)."""
    agora = time.monotonic()
    with _trava:
        fila = _acessos[ip]
        while fila and agora - fila[0] > 60:
            fila.popleft()
        if len(fila) >= _limite_por_minuto():
            return True
        fila.append(agora)
        if len(_acessos) > 5000:  # evita crescer sem limite
            for chave in [k for k, v in _acessos.items() if not v][:1000]:
                _acessos.pop(chave, None)
        return False


def _erro(status, mensagem, **extra):
    resposta = jsonify(dict(ok=False, erro=mensagem, **extra))
    resposta.status_code = status
    return resposta


@app.after_request
def _cabecalhos(resposta):
    resposta.headers['X-Content-Type-Options'] = 'nosniff'
    resposta.headers['Cache-Control'] = 'no-store'
    return resposta


@app.get('/saude')
def saude():
    return jsonify(ok=True, servico='acolia-pei-api', versao='1.0', configurada=bool(_token()))


@app.post('/pei')
def criar_pei():
    esperado = _token()
    if not esperado:
        return _erro(503, 'API não configurada: defina a variável PEI_API_TOKEN.')

    if _excedeu_limite(request.remote_addr or '-'):
        resposta = _erro(429, 'Muitas requisições. Aguarde um instante.')
        resposta.headers['Retry-After'] = '30'
        return resposta

    cabecalho = request.headers.get('Authorization', '')
    enviado = cabecalho[7:] if cabecalho.startswith('Bearer ') else ''
    if not hmac.compare_digest(enviado.encode('utf-8'), esperado.encode('utf-8')):
        resposta = _erro(401, 'Não autorizado.')
        resposta.headers['WWW-Authenticate'] = 'Bearer'
        return resposta

    if not request.is_json:
        return _erro(415, 'Envie o corpo como JSON (Content-Type: application/json).')

    corpo = request.get_json(silent=True)
    if corpo is None:
        return _erro(400, 'JSON inválido.')

    try:
        dados = validar_dados(corpo)
    except ErroDeValidacao as excecao:
        return _erro(422, 'Dados inválidos.', erros=excecao.erros)

    conteudo = gerar_pei_docx(dados)
    nome = nome_do_arquivo(dados)
    resposta = Response(conteudo, mimetype=TIPO_DOCX)
    resposta.headers['Content-Disposition'] = 'attachment; filename="%s"' % nome
    resposta.headers['Content-Length'] = str(len(conteudo))
    return resposta


@app.errorhandler(413)
def _grande(_):
    return _erro(413, 'Requisição grande demais.')


@app.errorhandler(404)
def _nao_achou(_):
    return _erro(404, 'Rota não encontrada.')


@app.errorhandler(405)
def _metodo(_):
    return _erro(405, 'Método não permitido.')


@app.errorhandler(500)
def _falha(_):
    return _erro(500, 'Erro interno ao gerar o documento.')


if __name__ == '__main__':
    # Execução local. Em produção use um servidor WSGI (gunicorn) atrás de HTTPS — veja README.md.
    app.run(host=os.environ.get('HOST', '127.0.0.1'), port=int(os.environ.get('PORT', '5000')))
