# API do gerador de PEI (Python)

Recebe **apenas os dados do aluno** e devolve um arquivo **.docx** com o modelo de
Plano Educacional Individualizado (PEI): a identificação vem preenchida; todo o resto
(equipe, histórico, metas, adaptações, AEE, família, acompanhamento e assinaturas) fica
em branco para a equipe preencher no Word. O site Acolia (PHP) chama esta API, salva o
arquivo na ficha do aluno e oferece o download.

> **Por que a API fica fora da hospedagem do site?** Hospedagens PHP gratuitas (como a
> InfinityFree) não executam Python. Hospede esta pasta em outro lugar (opções abaixo) e
> informe o endereço e o token em `acolia-site/includes/config.php`.

## Rotas
| Rota | Descrição |
|---|---|
| `GET /saude` | `{"ok": true}` — para conferir que está no ar (sem autenticação, não mostra segredos) |
| `POST /pei` | Corpo JSON (abaixo). Exige `Authorization: Bearer <PEI_API_TOKEN>`. Devolve o `.docx` |

```json
{
  "aluno":  {"nome": "Ana Souza Lima", "data_nascimento": "2015-04-10", "turma": "3º ano B",
             "necessidade_principal": "TEA", "observacoes": "texto livre (opcional)"},
  "escola": {"nome": "Escola Municipal Rui Barbosa"},
  "ano_letivo": 2026
}
```
Só `aluno.nome` é obrigatório. Datas aceitas: `AAAA-MM-DD` ou `DD/MM/AAAA`. Qualquer outro campo
enviado é **ignorado** (a API só usa dados do aluno e da escola).
Respostas de erro (JSON): `401` token inválido · `415` não é JSON · `400` JSON inválido ·
`413` corpo > 64 KB · `422` dados inválidos (com a lista `erros`) · `429` limite de pedidos · `503` sem token configurado.

## Rodar no seu computador (teste)
```bash
cd api-pei
python3 -m venv .venv && source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
export PEI_API_TOKEN="$(python3 -c 'import secrets; print(secrets.token_urlsafe(32))')"; echo $PEI_API_TOKEN
python3 app.py                                            # http://127.0.0.1:5000
curl -s -X POST http://127.0.0.1:5000/pei -H "Authorization: Bearer $PEI_API_TOKEN" \
     -H "Content-Type: application/json" -o pei.docx \
     -d '{"aluno":{"nome":"Ana Souza","data_nascimento":"2015-04-10","turma":"3º ano"},"escola":{"nome":"Escola X"}}'
```
No site, para testar localmente: `ACOLIA_PEI_API_URL = 'http://127.0.0.1:5000'` (http só é aceito para localhost).

## Publicar (produção) — sempre com HTTPS
Use **HTTPS** (o token e os dados do aluno trafegam nesta conexão). Opções comuns:
* **PythonAnywhere** (plano gratuito atende): crie um *Web app* Flask, envie estes arquivos, instale os
  requisitos no virtualenv, defina `PEI_API_TOKEN` no arquivo WSGI e recarregue. O HTTPS já vem incluído.
* **Render / Railway / Fly.io**: aponte para esta pasta, comando de início `gunicorn app:app`, defina a variável
  `PEI_API_TOKEN` no painel. HTTPS incluso.
* **VPS próprio**: `gunicorn -w 2 -b 127.0.0.1:5000 app:app` atrás de Nginx com certificado (Let's Encrypt).

Depois, em `acolia-site/includes/config.php`:
```php
define('ACOLIA_PEI_API_URL', 'https://seu-endereco-da-api');
define('ACOLIA_PEI_API_TOKEN', 'o mesmo valor de PEI_API_TOKEN');
```
(ou defina as variáveis de ambiente `ACOLIA_PEI_API_URL` e `ACOLIA_PEI_API_TOKEN`).

## Segurança e privacidade (LGPD)
* **Sem armazenamento:** a API não grava nada em disco e não registra o conteúdo das requisições; só o servidor web
  registra o código de status. Os dados do aluno existem na memória apenas durante a geração.
* **Autenticação:** token Bearer comparado em tempo constante; sem token configurado a API responde 503.
* **Entrada:** corpo máximo de 64 KB, tipos e tamanhos validados, caracteres de controle removidos; texto entra no
  Word como texto (nunca como XML/HTML).
* **Limite:** 30 pedidos/minuto por endereço (`PEI_API_LIMITE_POR_MINUTO`). Atrás de um proxy, o endereço visto é o do
  proxy — ajuste o limite ou limite no próprio proxy.
* O documento tem dados pessoais de criança/adolescente: o site o salva na ficha com acesso só da equipe vinculada
  (a família só vê se a coordenação autorizar).

## Testes
```bash
python3 -m unittest discover -s testes -v      # 17 testes (autenticação, validação, injeção de texto, limites, .docx válido)
```
