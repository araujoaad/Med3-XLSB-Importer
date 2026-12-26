# Plano de validação antes de ativar a escrita

## Factos observados nos ficheiros fornecidos

### Origem Med3.xls
Folha: `Medicoes`.

Secções identificadas:
1. Espaços e pé-direito
2. Paredes exteriores
3. Envidraçados exteriores
4. Portas exteriores
5. Coberturas e pavimentos exteriores
6. Paredes para ENU
7. Portas para ENU
8. Pavimentos para ENU
9. Coberturas para ENU
10. Envidraçados para ENU
11. Terreno
12. PTL's

### Destino XLSB
Folha: `Introducao de Dados`.
A secção `Levantamento Dimensional` está na linha 143 neste exemplar.

A primeira tabela tem o cabeçalho na linha 145. Os títulos visíveis incluem:
- Divisão
- Área (m2)
- Pé Direito (m)
- Inércia da Divisão

Há dois blocos lado a lado na tabela de divisões. A linha 143 e a linha 145 não devem ser tratadas como posições fixas para todas as versões do modelo.

## Validações necessárias

1. Obter exemplos do XLSB com diferentes dados preenchidos acima da linha 143.
2. Comparar a localização efetiva de cada tabela em cada exemplo.
3. Identificar os eventos VBA acionados pela introdução de cada tipo de registo.
4. Determinar como as linhas são disponibilizadas: botão, macro, fórmula, evento Worksheet_Change ou outro mecanismo.
5. Confirmar se as macros exigem que o utilizador selecione a célula antes de escrever.
6. Confirmar as células editáveis e a forma autorizada de lidar com proteção.
7. Definir regras para valores em falta, nomes repetidos, orientação e arredondamentos.
8. Testar com cópias descartáveis e comparar resultados/cálculos antes e depois.

## Critério de aprovação

Só ativar uma secção quando:
- os destinos forem encontrados dinamicamente ou confirmados por um perfil de versão;
- todas as colunas estiverem identificadas sem ambiguidade;
- a sequência de escrita tiver sido testada no Excel;
- o resultado for lido de volta e validado;
- o ficheiro original permanecer intacto.
