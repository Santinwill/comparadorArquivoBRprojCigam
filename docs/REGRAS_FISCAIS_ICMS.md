# Regras Fiscais de ICMS

## Projeto: Comparador Fiscal Base Fiscal x CIGAM

Este documento consolida as regras de negócio confirmadas e implementadas para a validação de ICMS no Comparador Fiscal.

O objetivo é manter as regras fiscais separadas da leitura dos arquivos, normalização, matching e exportação do relatório. Não devem ser criadas novas interpretações fiscais com base apenas nos dados encontrados. Qualquer ampliação depende de documentação ou confirmação formal da regra.

---

## 1. Escopo das validações

### 1.1 Validações por item

- CST/CSOSN do XML x CST do CIGAM;
- `VLR_ICMS` do XML x `VLR_ICMS` do CIGAM.

### 1.2 Validações consolidadas por NF + CST/CSOSN do CIGAM

- `ICMS_OUTROS`;
- `ICMS_NAO_TRI`.

As validações são independentes. Uma divergência de CST não impede a validação dos valores internos do CIGAM conforme o CST efetivamente registrado, desde que exista uma regra cadastrada para esse CST.

---

## 2. Estados das validações

- **CORRETO**: existe regra cadastrada e o valor atende à regra.
- **ERRADO**: existe regra, há dados suficientes, mas o valor não atende à regra.
- **REVISÃO**: a validação não pode ser concluída com segurança.

Hierarquia do resultado geral:

```text
ERRADO > REVISÃO > CORRETO
```

1. Qualquer resultado `ERRADO` faz o resultado geral ser `ERRADO`.
2. Sem erro, qualquer resultado `REVISÃO` faz o resultado geral ser `REVISÃO`.
3. O resultado geral será `CORRETO` somente quando todas as validações aplicáveis estiverem corretas.

---

## 3. Regras CST/CSOSN do XML x CST do CIGAM

| CST/CSOSN XML | Condição | CST esperado no CIGAM |
|---|---|---:|
| 000 | **Igualdade com CST CIGAM 000 (prioridade sobre demais condições)** | 000 |
| 000 | CFOP 1101/2101, 1102/2102, 1151/2151, 1152/2152, 2949, 1201/2201 ou 1202/2202 | 000 |
| 000 | TO 2949B, 2949F ou 2949D | 000 |
| 000 | Demais CFOPs, sem TO especial | 090 |
| 020 | **Igualdade com CST CIGAM 020 (prioridade sobre demais condições)** | 020 |
| 020 | Somente 1101/2101, 1151/2151, 1152/2152, 1201/2201 ou 1202/2202 | 020 |
| 020 | CFOP fora da lista especial | 090 |
| 020 | CFOP ausente | REVISÃO |
| 040 | Qualquer CFOP | 040 |
| 041 | Qualquer CFOP | 041 |
| 051 | Qualquer CFOP | 051 |
| 054 | Qualquer CFOP | 054 |
| 060 | Qualquer CFOP | 060 |
| 061 | Somente 1653/2653 ou 1407/2407 | 060 |
| 090 | Qualquer CFOP | 090 |
| CSOSN 101 | Somente 1101/2101 | 000 |
| CSOSN 102 | Qualquer CFOP | 090 |

### 3.1 CST XML 000

**Prioridade: se o CIGAM possuir CST `000`, o resultado é `CORRETO` independentemente de CFOP ou TO.** Essa igualdade tem prioridade sobre as demais condições.

O CIGAM deve possuir CST `000` quando:

- o CFOP for 1101/2101, 1102/2102, 1151/2151, 1152/2152, 2949, 1201/2201 ou 1202/2202; ou
- a TO for 2949B, 2949F ou 2949D.

Para todas as demais CFOPs, sem TO especial, o CST esperado no CIGAM é `090`.

Se CFOP e TO estiverem ambos ausentes, o resultado será `REVISÃO`. A ausência não deve ser interpretada automaticamente como CST esperado `090`.

### 3.2 CST XML 020

**Prioridade: se o CIGAM possuir CST `020`, o resultado é `CORRETO` independentemente de CFOP ou TO.** Essa igualdade tem prioridade sobre as demais condições.

Sem igualdade (CIGAM ≠ 020), o CST esperado no CIGAM é:

- `020` para CFOP da lista especial: 1101/2101, 1151/2151, 1152/2152, 1201/2201, 1202/2202;
- `090` para CFOPs fora da lista especial (ex.: 5102);
- `REVISÃO` quando o CFOP necessário estiver ausente.

Se o CIGAM possuir o CST esperado → `CORRETO`.
Se o CIGAM for diferente do CST esperado → `ERRADO`.

Exemplo: XML 020 + CIGAM 090 + CFOP 5102 = `CORRETO`.

CFOP ausente resulta em `REVISÃO`. Não determinar automaticamente outro CST.

### 3.3 CST XML 040, 041, 051, 054, 060 e 090

Cada código deve permanecer igual no CIGAM para qualquer CFOP. Outro CST no CIGAM resulta em `ERRADO`.

### 3.4 CST XML 061

O CST esperado no CIGAM é `060`, exclusivamente para:

- 1653/2653;
- 1407/2407.

CFOP fora da lista resulta em `ERRADO`, mesmo que o CIGAM esteja em `060`. CFOP ausente resulta em `REVISÃO`.

Se o CIGAM permanecer em `061`, o CST será `ERRADO`. Como não existe regra de valores cadastrada para CST CIGAM `061`, `ICMS_OUTROS` e `ICMS_NAO_TRI` serão `REVISÃO`.

### 3.5 CSOSN XML 101

O CST esperado no CIGAM é `000`, exclusivamente para CFOP 1101/2101. Outra CFOP resulta em `ERRADO`. CFOP ausente resulta em `REVISÃO`.

### 3.6 CSOSN XML 102

Para qualquer CFOP, o CST esperado no CIGAM é `090`. Outro CST resulta em `ERRADO`.

### 3.7 CST/CSOSN sem regra cadastrada

```text
STATUS_CST = REVISÃO
MOTIVO = CST/CSOSN sem regra fiscal cadastrada
```

Não considerar automaticamente como correto apenas porque XML e CIGAM apresentam o mesmo código.

### 3.8 Limite da regra documentada

Não converter automaticamente CFOPs de saída em CFOPs de entrada e não acrescentar TOs não documentadas. Exemplos como 6151, 6152, 1352A, 2151A, 2152A e 2352A não devem ser tratados como equivalentes às regras existentes sem nova documentação formal.

---

## 4. Regra do VLR_ICMS

O `VLR_ICMS` é comparado diretamente entre XML/Base Fiscal e CIGAM, item a item.

```text
VLR_ICMS XML = VLR_ICMS CIGAM  -> CORRETO
VLR_ICMS XML != VLR_ICMS CIGAM -> ERRADO
```

Não recalcular usando `BASE_ICMS x alíquota`. O valor do XML é a referência.

Se o valor estiver ausente ou inválido em um dos lados, o resultado será `REVISÃO`.

---

## 5. Precisão monetária

Todas as regras fiscais monetárias utilizam `Decimal` com precisão de até cinco casas decimais e sem tolerância.

```text
100 = 100,0 = 100,00000
100,00000 != 100,00001
```

- diferença de `0,00001` resulta em `ERRADO`;
- campo ausente permanece ausente e não é convertido automaticamente para zero;
- a exibição no Excel pode omitir zeros finais, mas a comparação interna preserva até cinco casas decimais.

---

## 6. Campos usados nos cálculos internos do CIGAM

```text
Valor do Produto = VLR_ENTRADA
Base de cálculo do ICMS = BASE_ICMS
```

---

## 7. Identificação da NF e agrupamento fiscal

Chave recomendada da NF:

```text
CD_UNI_NEG
+ NF
+ CNPJ_CPF
+ DATA_EMISSAO
+ MODELO_FORMULARIO
```

Chave dos grupos consolidados:

```text
CHAVE DA NF + CST/CSOSN efetivamente existente no CIGAM
```

O agrupamento usa todos os registros CIGAM do conjunto processado, não apenas os itens que tiveram matching com a Base Fiscal. Isso evita calcular totais incompletos.

---

## 8. Regras de ICMS_OUTROS e ICMS_NAO_TRI

| CST/CSOSN no CIGAM | ICMS_OUTROS esperado | ICMS_NAO_TRI esperado |
|---|---:|---:|
| 051 | Soma de `VLR_ENTRADA` do grupo | 0 |
| 054 | Soma de `VLR_ENTRADA` do grupo | 0 |
| 060 | Soma de `VLR_ENTRADA` do grupo | 0 |
| 090 | Soma de `VLR_ENTRADA` do grupo | 0 |
| CSOSN 101 | Soma de `VLR_ENTRADA` do grupo | 0 |
| CSOSN 102 | Soma de `VLR_ENTRADA` do grupo | 0 |
| 020 | Soma de `VLR_ENTRADA` do grupo (ICMS_OUTROS) | Soma de (`VLR_ENTRADA` - `BASE_ICMS`) do grupo (ICMS_NAO_TRI) |
| 040 | 0 | Soma de `VLR_ENTRADA` do grupo |
| 041 | 0 | Soma de `VLR_ENTRADA` do grupo |

### 8.1 CST 020

```text
ICMS_OUTROS esperado = SOMA(VLR_ENTRADA) do grupo (NF + CST)
ICMS_NAO_TRI esperado = SOMA(VLR_ENTRADA - BASE_ICMS) do mesmo grupo
```

Se `VLR_ENTRADA` ou `BASE_ICMS` estiver ausente ou inválido em qualquer item necessário ao cálculo, o campo correspondente será `REVISÃO`.

### 8.2 CST 040 e 041

```text
ICMS_OUTROS esperado = 0
ICMS_NAO_TRI esperado = SOMA(VLR_ENTRADA do grupo)
```

### 8.3 CST 051, 054, 060, 090 e CSOSN 101/102

```text
ICMS_OUTROS esperado = SOMA(VLR_ENTRADA do grupo)
ICMS_NAO_TRI esperado = 0
```

### 8.4 CSTs sem regra de valores

CST `000`, `061`, `N0` e qualquer outro código não contemplado na tabela resultam em `REVISÃO` para `ICMS_OUTROS` e `ICMS_NAO_TRI`.

---

## 9. Totais repetidos pelo CIGAM

O CIGAM repete os totais de `ICMS_OUTROS` e `ICMS_NAO_TRI` em cada item pertencente ao mesmo grupo NF + CST/CSOSN.

Portanto:

1. não somar os valores já gravados em `ICMS_OUTROS` ou `ICMS_NAO_TRI`;
2. calcular o total esperado a partir de `VLR_ENTRADA` e `BASE_ICMS`;
3. comparar cada linha do grupo com o mesmo total esperado;
4. se uma linha estiver diferente, somente essa linha recebe erro no campo, mas o grupo/NF deve constar como contendo divergência.

Notas com CSTs diferentes formam grupos independentes. Nunca usar o total geral da NF no lugar do total por CST/CSOSN.

---

## 10. Campos ausentes

Campo obrigatório ausente ou inválido:

```text
STATUS = REVISÃO
MOTIVO = identificar exatamente o campo ausente ou inválido
```

Ausência de dado não representa erro comprovado e não deve ser convertida automaticamente para zero.

---

## 11. Itens sem correspondência ou matching ambíguo

### Item do XML não localizado no CIGAM

```text
STATUS_GERAL = REVISÃO
MOTIVO = Item do XML não localizado no CIGAM
```

### Item do CIGAM não localizado no XML

`STATUS_CST` e `STATUS_VLR_ICMS` serão `REVISÃO`. `ICMS_OUTROS` e `ICMS_NAO_TRI` ainda podem ser validados internamente quando houver dados suficientes e regra para o CST do CIGAM.

### Mais de um candidato de matching

Usar número ou sequência do item quando houver identificação segura. Se permanecer mais de um candidato, o resultado será `REVISÃO`. Nunca escolher automaticamente o primeiro registro.

---

## 12. Apresentação no relatório Excel

O relatório mantém o layout original, sem criar colunas adicionais de status, valores esperados ou motivos.

As regras fiscais são representadas diretamente nas células existentes dos pares `BASE_*` e `CIGAM_*`:

| Cor | Significado |
|---|---|
| Verde | A regra fiscal foi atendida (`CORRETO`) |
| Vermelho | A regra fiscal foi descumprida (`ERRADO`) |
| Amarelo | A validação depende de revisão (`REVISÃO`) |

A coloração fiscal é aplicada aos campos:

- `CTS_ICMS`;
- `VLR_ICMS`;
- `ICMS_OUTROS`;
- `ICMS_NAO_TRI`.

A cor deve ser preservada mesmo em linhas com destaque de baixa confiança de matching.

---

## 13. Separação de responsabilidades

O matching responde:

```text
Qual item da Base Fiscal/XML corresponde a qual item do CIGAM?
```

As regras fiscais respondem:

```text
Após a correspondência, o tratamento fiscal está correto?
```

As regras fiscais não devem alterar nem forçar correspondências duvidosas.

---

## 14. Fluxo lógico implementado

```text
Carregar registros do CIGAM e Base Fiscal
    -> realizar matching dos itens
    -> calcular grupos por NF + CST/CSOSN CIGAM
    -> validar CST/CSOSN por item
    -> validar VLR_ICMS por item
    -> validar ICMS_OUTROS por grupo e por linha
    -> validar ICMS_NAO_TRI por grupo e por linha
    -> classificar CORRETO / ERRADO / REVISÃO
    -> gerar Excel no layout original com cores fiscais
```

---

## 15. Diretrizes para manutenção

1. Preservar a separação entre matching, regras fiscais e exportação Excel.
2. Usar `Decimal` para valores monetários.
3. Normalizar CST/CSOSN, CFOP, TO e valores antes das comparações.
4. Não aplicar tolerância monetária.
5. Não transformar campos vazios em zero.
6. Não escolher correspondências ambíguas automaticamente.
7. Não ampliar regras fiscais sem documentação ou confirmação formal.
8. Registrar internamente valor esperado, encontrado, status e motivo para auditoria, mesmo que esses dados não sejam exibidos em novas colunas no Excel.
9. Manter a estrutura preparada para futuras regras de PIS, COFINS e IPI.

---

## 16. Exceção para Notas de Serviço (MODELO_FORMULARIO 01)

Para notas fiscais de serviço com `MODELO_FORMULARIO = 01`:

- `NCM` / `CD_CLASS_FISCAL` **não é obrigatório**;
- **Não gerar divergência de NCM** (o campo não deve ser comparado);
- **Não incluir NCM em `DIFFERENT_FIELDS`**;
- Preservar as demais comparações (CST, VLR_ICMS, ICMS_OUTROS, ICMS_NAO_TRI) e o matching normal.

Essa exceção aplica-se apenas ao campo NCM/CD_CLASS_FISCAL. Todos os demais campos fiscais continuam sendo validados conforme as regras padrão.
