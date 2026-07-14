# Observação

Este projeto foi desenvolvido para automatizar um processo interno específico, considerando regras de negócio, estrutura de dados e fluxo de trabalho próprios do ambiente em que foi utilizado.

Embora o código seja totalmente funcional, sua utilização em outros contextos pode exigir adaptações conforme as necessidades de cada organização.

Dentro do cenário para o qual foi desenvolvido, a ferramenta desempenha sua finalidade com eficiência, estabilidade e confiabilidade.


# Radar Legislativo

Aplicação desktop em Python para identificar proposições legislativas em publicações, validar dados pela API pública da Câmara dos Deputados e gerar planilhas consolidadas para análise.

> Projeto independente e open source. Não é um produto oficial, não possui vínculo institucional e utiliza apenas fontes públicas.

## Funcionalidades

- Identificação de PL, PLP, PEC, MPV, PDL, PRC, REQ, RIC, RCP, INC e MSC.
- Validação pela API de Dados Abertos da Câmara dos Deputados.
- Situação atual e link oficial da proposição.
- Classificação de contexto legislativo.
- Tratamento conservador de proposições sem ano.
- Redução de falsos positivos de `PL` como Partido Liberal.
- Exclusão de formatos legislativos portugueses.
- Leitura opcional de links externos.
- Ranking por frequência e engajamento.
- Relatórios de auditoria e revisão manual.
- Links clicáveis no Excel.
- Interface gráfica e geração de executável único para Windows.

## Requisitos da planilha

A aplicação procura as colunas:

- `Title`
- `Url`
- `Domain`
- `Tags`
- `Engagement Score`

A linha do cabeçalho pode estar abaixo das primeiras linhas da planilha. O sistema tenta localizá-la automaticamente.

## Instalação

```bash
git clone https://github.com/SEU-USUARIO/radar-legislativo.git
cd radar-legislativo
python -m venv .venv
```

No Windows:

```bat
.venv\Scripts\activate
pip install -r requirements.txt
python radar_legislativo.py
```

## Gerar executável

Execute:

```bat
GERAR_EXE.bat
```

O executável será criado na pasta `dist`.

<img width="1056" height="880" alt="image" src="https://github.com/user-attachments/assets/34a4e2ef-b903-4394-b7ce-3b254a0f35b1" />


## Modos

**Modo rápido:** faz a extração local, sem consultar a API.

**Modo profissional:** consulta a API pública e tenta complementar a identificação usando links externos quando necessário.

## Saída

O Excel final contém as abas:

- `Publicacoes`
- `Resumo Geral`
- `Ranking Projetos`
- `Auditoria`
- `Classificacao Escopo`
- `Todos Projetos`
- `Itens Ignorados`

## Limitações conhecidas

- Links externos podem bloquear automação, exigir JavaScript ou expirar.
- Publicações sem o ano da proposição podem exigir revisão manual.
- A existência de proposições com o mesmo número em anos diferentes impede inferência segura.
- A classificação por texto é uma ferramenta de apoio e não substitui revisão humana.

## Privacidade

O aplicativo processa arquivos localmente. No modo profissional, envia somente os parâmetros necessários às APIs e páginas públicas consultadas. Não inclua no repositório planilhas reais, credenciais ou dados pessoais.

## Licença

MIT. Consulte [LICENSE](LICENSE).

## Autor

Desenvolvido por **Deivid Brito**.
