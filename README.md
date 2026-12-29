# Verificação de Resoluções da ANA

Automação em Python que acompanha a [página de resoluções da ANA](https://www.gov.br/ana/pt-br/assuntos/regulacao-e-fiscalizacao/normativos-e-resolucoes/resolucoes) (Agência Nacional de Águas e Saneamento Básico) e avisa por e-mail quando algo é adicionado ou removido.

> **Status: protótipo.** O código publicado está em modo de teste: ele compara os arquivos JSON já salvos, mas não acessa o site. Veja [Configuração](#configuração).

## Como funciona

1. O Selenium abre a página e extrai título, descrição e link de cada resolução.
2. O resultado é salvo em `atual.json` e comparado com `antigo.json`.
3. As diferenças são gravadas em `alteracoes.json`.
4. Se houver mudanças, o Outlook envia um e-mail com a lista.
5. Após 7 execuções seguidas sem mudanças, é enviado um e-mail informando isso.

## Tecnologias

- Python
- Selenium
- Microsoft Outlook, por meio do pywin32
- PyInstaller, para gerar o executável

## Configuração

Pré-requisitos: Windows, Google Chrome, ChromeDriver compatível e o Outlook clássico configurado.

```powershell
git clone https://github.com/gus7avoh/verificacao_de_resolucoes_ANA.git
cd verificacao_de_resolucoes_ANA
pip install selenium webdriver-manager pywin32
```

No início do `main.py`, ajuste:

| Constante | Valor |
| --- | --- |
| `CHROME_DRIVER_PATH` | Caminho do ChromeDriver |
| `CAMINHO_JSON_*` | Caminhos dos arquivos JSON |
| `EMAIL` | Lista de destinatários, como `["nome@exemplo.com"]` |

Para consultar o site, altere `teste = True` para `teste = False` na função `main()`. Depois, execute:

```powershell
python main.py
```

## Estrutura

| Arquivo | Conteúdo |
| --- | --- |
| `main.py` | Código da automação |
| `atual.json` | Última lista obtida |
| `antigo.json` | Lista usada na comparação |
| `alteracoes.json` | Diferenças encontradas |
| `Contagem.json` | Execuções seguidas sem mudanças |
| `conteudo_original/` | Documentos de exemplo |

## Próximos passos

- [ ] Remover o modo de teste do código
- [ ] Mover caminhos e destinatários para um arquivo de configuração
- [ ] Agendar a execução automática

## Autor

**Gustavo Henrique Alves Maciel** · [GitHub](https://github.com/gus7avoh) · [LinkedIn](https://www.linkedin.com/in/gustavoham/)
