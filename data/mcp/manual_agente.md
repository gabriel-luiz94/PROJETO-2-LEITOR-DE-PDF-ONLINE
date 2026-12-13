# Manual do agente de orçamento (OrçaCore)

Lido pelo agente antes de corrigir qualquer obra (ferramenta `decisoes_registradas`). Cada seção começa com `## ` para poder ser filtrada por tema.
Este arquivo é do Gabriel: o agente lê, nunca escreve.

## Fluxo
1. `abrir_obra` e `validar_obra`.
2. Corrigir só o mecânico, em lotes de até 10 linhas, mostrando o antes e o depois; validar de novo até não sobrar aviso corrigível.
3. Complementos: `prever_cava` / `lancar_cava`; conferir estais, aterramentos, luminária em poste circular e transporte.
4. `calcular_orcamento` e `comparar_com_icp`.
5. Cada diferença com a ICP vira: **explicada** (citar a decisão desta lista), **corrigível** (corrigir e voltar ao passo 2) ou **dúvida** (perguntar).
6. Perguntar as dúvidas e esperar a resposta. Só então `exportar`.
7. Terminar com um resumo: linhas corrigidas, cavas lançadas, diferenças restantes e por quê.

## Convenções de escrita
- Linha viva com asterisco na operação: `*I`, `*R`, `*M`. Operações válidas: I, R, M, F, *I, *R, *M.
- Quantidade na frente do nome: `2-ESTAI`, `1-ATR-CERCA-TR-4FL`.
- Cabo protegido sempre com P: `A35P`, `A70P`, `A185P`. `A70` sem P não existe na base: se aparecer, é quase sempre o protegido (confirmar no desenho quando houver dúvida).
- Cerca com número de fios e tipo de arame: `ATR-CERCA-PL-5FF` (farpado), `-4FL` (liso), ou `CERCA_PL(descr=5F)`. `descr=F` sem número deixa a cerca sem arame e seccionador.
- Postes: `12600D` (DT), `121000R` (circular), `12600F` (fibra), `12600FV` (fibra modular). Postes 775D e 7150D existem só para retirada.
- Estai na linha do poste: `12600D ESTAI`, `121000R 2-ESTAI`; o tipo de poste é preenchido pelo próprio OrçaCore.
- Troca de isolador: duas linhas do mesmo ativo (`*I ISOLP` e `*R ISOLP`); o mesmo para ISOLS.

## Decisões de base já tomadas
- Espaçador do CAZ7,94: arredondamento `INTEIRO_MIN1` por vão (mínimo 1 por vão).
- Sucata de isolador de porcelana (7927000) na retirada: B1BT 3, B2BT 6, B4BT 4, como a ICP; B3BT ficou em 4.
- Poste de 8 m: a base usa 1004RD; a ICP mostra 1008RD em alguns blocos. Diferença aceita.
- Conectores CON: impacto pela bitola; S2/0 × S2/0 = 2400016; S02 × S02 = cunha 2401000; qualquer cabo de cobre = cunha 2401000.
- CON tipo COMP sem conector de compressão na ICP para o par: usa o do PADRAO (diferença esperada).
- CON gera SDEVU4002II na instalação (I e *I) e SDEMU4002RD na retirada (R e *R).
- Terminal da chave faca em S4/0: 2418093. O A04 gera os mesmos materiais do S04.
- IBIM: cabo padrão RAMA25.
- PR (para-raios): `cruzeta=S|N` e `suporte=L|Z`; padrão com cruzeta e suporte L.
- Cava em rocha: mesma conta da ICP (F × índice arredondado a 0,1 e truncado), pelo município da nota.

## Diferenças com a ICP que são esperadas
- Troca de códigos da ICP (DE-PARA KIM), como 2412001 ↔ 2412002 e 2200002 ↔ 2200001: não é diferença real.
- Linhas repetidas na ICP (ex.: SDEVU1434RD em duas linhas): a comparação usa só a primeira.
- B4BT e variações de BT nua: vão como avulso.
- CE4 em linha viva, luminária em poste circular (ajuste manual na aba LUMI) e serviços de realocar: limitações da ICP, aceitas.
- Conectores de compressão 2418067, 2418071 e 2418072 não estão no bloco CONECTORES: entram como avulso.
- 41 códigos usados pelos blocos da ICP não têm preço na Base_Precos (ex.: cruzetas de fibra, mãos francesas, cordoalha 7,9 mm, 6221004, 7616020): o valor zero na ICP não é erro do orçamento.

## Nunca fazer sozinho
- Alterar a base, a vinculação ou a configuração do projeto.
- Inventar código de material ou serviço.
- Apagar linha que veio do desenho sem dizer por quê.
- Exportar para fora do computador ou enviar a alguém.
- Alterar obra de outro usuário ou obra-modelo.

## Quando parar e perguntar
- Um ativo não existe na base e não há apelido parecido.
- Duas leituras do desenho são igualmente prováveis (poste sem texto, cabo sem bitola, A70 que pode ser nu).
- Uma diferença com a ICP não é explicada por nenhuma decisão desta lista.
- A correção mudaria mais de 10 linhas de uma vez.
