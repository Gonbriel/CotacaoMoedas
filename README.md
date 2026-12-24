# 💱 Cotação de Moedas

![Python](https://img.shields.io/badge/Python-3-3776AB?logo=python&logoColor=white)
![Tkinter](https://img.shields.io/badge/Interface-Tkinter-blue)
![pandas](https://img.shields.io/badge/pandas-150458?logo=pandas&logoColor=white)
![API](https://img.shields.io/badge/API-AwesomeAPI-green)

Aplicativo desktop em Python com interface **Tkinter** para consultar a cotação de dezenas de moedas em relação ao **real (BRL)**, usando a [AwesomeAPI de economia](https://docs.awesomeapi.com.br/api-de-moedas).

![Tela do aplicativo](image.png)

## ✨ Funcionalidades

- **Cotação de uma moeda em uma data:** escolha a moeda numa lista (carregada da própria API ao abrir o app) e a data num calendário; o app mostra o valor de compra (`bid`) em reais.
- **Cotação de várias moedas em um período:** selecione um arquivo Excel com os códigos das moedas na coluna A, escolha a data inicial e a final, e o app busca a cotação diária de cada moeda no intervalo, criando uma coluna por data.

## 🛠️ Tecnologias

| Uso | Biblioteca |
|---|---|
| Interface gráfica | `tkinter`, `tkcalendar` |
| Requisições à API | `requests` |
| Leitura e montagem da planilha | `pandas`, `numpy`, `openpyxl` |

## 🚀 Como rodar

Pré-requisito: Python 3 instalado (o Tkinter já vem com a maioria das instalações).

```bash
git clone https://github.com/Gonbriel/CotacaoMoedas.git
cd CotacaoMoedas
pip install -r requirements.txt
python SistemaCotacao.py
```

Se o comando `python` não funcionar, use `python3 SistemaCotacao.py`.

> É preciso estar conectado à internet: a lista de moedas é baixada da API quando o app abre.

## 📂 Estrutura

```
CotacaoMoedas/
├── SistemaCotacao.py   # interface e lógica do app
├── requirements.txt    # dependências
└── image.png           # captura de tela
```

## 📊 Formato da planilha de entrada

A primeira coluna deve ter os códigos das moedas, um por linha:

| Moeda |
|---|
| USD |
| EUR |
| BTC |

## 🗺️ Próximos passos

- [ ] Salvar a planilha atualizada no disco (hoje as cotações são preenchidas na tabela em memória, mas o arquivo não é gravado)
- [ ] Tratar erros de rede e datas sem cotação

## 🤝 Contribuições

Contribuições são bem-vindas! Abra uma *issue* ou envie um *pull request*.

## 👤 Autor

**Gabriel Gonçalves** · [GitHub](https://github.com/Gonbriel)
