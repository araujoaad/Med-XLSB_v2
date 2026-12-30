# Importar Medições e Soluções

Copia os dados das medições (`.xls`) e das soluções construtivas (`.xls`) para a folha **Introdução de Dados** da folha de cálculo (`.xlsb`).

**O ficheiro original nunca é alterado.** É criada uma cópia `..._importado_DATA.xlsb` na mesma pasta, com um relatório `.txt`.

## O que precisa
- Windows 10 ou 11
- Microsoft Excel instalado (versão de secretária)
- Não é preciso instalar mais nada

## Como usar
1. Nesta página do GitHub, carregue no botão verde **Code** e depois em **Download ZIP**.
2. No ZIP descarregado: botão direito > **Propriedades** > marque **Desbloquear** (se aparecer) > OK.
3. Botão direito no ZIP > **Extrair tudo**.
4. Feche o Excel e faça duplo clique em **IMPORTAR.bat**.
5. Aparecem três janelas:
   - 1 de 3: ficheiro de **medições** (Cancelar = não importar medições)
   - 2 de 3: ficheiro de **soluções** (Cancelar = não importar soluções)
   - 3 de 3: folha de cálculo **.xlsb**
6. Quando há soluções, o Excel fica visível enquanto o programa escreve. Não lhe toque; se aparecer uma mensagem, carregue em OK.
7. Leia o relatório, abra a cópia criada e confirme os dados.

## Medições: para onde vão os dados
| Medições | Folha de cálculo |
|---|---|
| 1 Espaços e pé-direito | Tabela 1 |
| 2 Paredes exteriores | Tabela 4 |
| 3 Envidraçados exteriores | Tabela 12 (o código E1, E2... escolhe a solução) |
| 4 e 5 Pavimentos / coberturas exteriores | Tabelas 6.1 / 8.1 |
| 6 Portas exteriores | Tabela 15 |
| 7, 8, 9 Terreno | Tabelas 16.1, 17.2, 18.2 |
| 10 PTL exteriores | Tabela 19 (linhas 1039 a 1046, ordem fixa) |
| 11 ENU | Tabela 20 (só o nome; ADJACENTE = Edifício Adjacente) |
| 12 Paredes e portas ENU | Tabela 23 |
| 13 e 14 Pavimentos / coberturas ENU | Tabelas 26 / 29 |
| 15 Envidraçados ENU | Tabela 32 |
| 16 PTL ENU | Tabela 33 (linhas 1497 a 1504; escolher o ENU à mão) |

## Soluções: para onde vão a descrição e o U
A coluna J do ficheiro indica `Elemento|Localização`. Descrição = coluna H (ou B, se não houver H); U = coluna E.

| Elemento | Exterior | ENU | Solo |
|---|---|---|---|
| Parede | Tabela 3 | Tabela 22 | Tabela 18.1 (sem U) |
| Pavimento | Tabela 6 | Tabela 25 | Tabela 16.1 / 17.1 (sem U) |
| Cobertura | Tabela 8 | Tabela 28 | |
| Envidraçado | Tabelas 10 e 11 | Tabela 31 | |
| Porta | Tabela 14 | Tabela 22 | |

PTP: escreva `PTP` na coluna J (por exemplo `PTP|Paredes|Exterior`).

A partir da segunda solução do mesmo elemento, o programa tem de escolher o "Tipo de Solução" numa lista da folha. **Confirme essas escolhas** (estão indicadas no relatório).

## Campos preenchidos automaticamente
| Tabela | Campos |
|---|---|
| 3 (paredes ext.) | Incorpora PTP's: "Não" se as soluções tiverem PTP, senão "Sim" |
| 4 | Cor, fachada ventilada, grau de ventilação, emissividade |
| 8.1 | Cor, revestimento ventilado |
| 11 | g, FS global, classe, tipo de vidro, fração envidraçada |
| 12 / 15 | Vão à face exterior = Não / Cor |
| 16.2 | Rf = 1/U-0,26, perímetro (PTL Terr), espessura e isolamento da parede |
| 19 / 33 | Tipo, comprimento, "Valores Tabelados", informações e posição do isolamento |
| 20 | Norma 13789 = Não, ventilação |
| 22 | Incorpora PTP's: paredes "Sim", portas "Não" |
| 29 | Cor, grau de ventilação, emissividade, U |

Os valores fixos podem ser alterados em `programa/configuracao.ini`.

## Alterar os códigos (PDE1, VE1, ...) e os valores fixos
Abra `programa/configuracao.ini` com o Bloco de Notas.

## Problemas comuns
- **O Windows mostra um aviso azul:** "Mais informações" > "Executar mesmo assim".
- **"Estrutura diferente":** a folha de cálculo é de outra versão; o programa precisa de ser adaptado.
- **Computador da empresa que bloqueia scripts:** fale com o responsável de informática.
