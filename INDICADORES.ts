function main(workbook: ExcelScript.Workbook) {
    const indicadores = workbook.getWorksheet("Indicadores");
    const sinan = workbook.getWorksheet("SINAN");
    const procv = workbook.getWorksheet("procv");
    const gal = workbook.getWorksheet("gal");
    const cobertura = workbook.getWorksheet("COBERTURA VACINAL");

    console.log("Iniciando script...");

    // Obter dados da planilha SINAN
    let sinanData = sinan.getUsedRange().getValues();
    let cabecalhos = sinanData[0];
    let dados = sinanData.slice(1);

    const idxNU_NOTIFIC = cabecalhos.indexOf("NU_NOTIFIC");
    const idxNM_PACIENT = cabecalhos.indexOf("NM_PACIENT");
    const idxNU_ANO = cabecalhos.indexOf("NU_ANO");
    const idxSEM_PRI = cabecalhos.indexOf("SEM_PRI");
    const idxDT_SIN_PRI = cabecalhos.indexOf("DT_SIN_PRI");
    const idxID_MN_RESI = cabecalhos.indexOf("ID_MN_RESI");
    const idxID_MUNICIP = cabecalhos.indexOf("ID_MUNICIP");
    const idxDT_NOTIFIC = cabecalhos.indexOf("DT_NOTIFIC");
    const idxDT_INVEST = cabecalhos.indexOf("DT_INVEST");
    const idxCLASSI_FIN = cabecalhos.indexOf("CLASSI_FIN");
    const idxCRITERIO = cabecalhos.indexOf("CRITERIO");
    const idxCS_VACINA = cabecalhos.indexOf("CS_VACINA");
    const idxNU_IDADE = cabecalhos.indexOf("NU_IDADE");
    const idxDT_DOSE_N = cabecalhos.indexOf("DT_DOSE_N");
    const idxDT_INICIO_ = cabecalhos.indexOf("DT_INICIO_");
    const idxID_CNS_SUS = cabecalhos.indexOf("ID_CNS_SUS");
    // --------- sinais e sintomas ----------
    const idxID_TOSSE = cabecalhos.indexOf("ID_TOSSE");
    const idxID_CORIZA = cabecalhos.indexOf("ID_CORIZA");
    const idxID_CONJUNT = cabecalhos.indexOf("ID_CONJUNT");
    const idxID_ARTRALG = cabecalhos.indexOf("ID_ARTRALG");
    const idxID_GANGLIOS = cabecalhos.indexOf("ID_GANGLIOS");
    // -------------- fim ------------------
    let idxDT_COL_1 = cabecalhos.indexOf("DT_COL_1");
    const idxCS_VACINAL = cabecalhos.indexOf("CS_VACINAL");

    // ========================================================
    // OBTENDO DATAS DE COLETA DO GAL NÃO PREENCHIDAS NO SINAN
    // ========================================================
    const galValues = gal.getUsedRange().getValues() as (string | number | null)[][];

    const idxGAL_PACIENTE = 1;   // coluna B
    const idxGAL_CNS = 2;   // coluna C
    const idxGAL_DT_CADAST = 15;  // coluna P
    const idxGAL_DT_RECEB = 16; // coluna Q
    const idxGAL_DT_LIB = 17; // coluna R

    //Criar um mapa de busca para acelerar matching por CNS
    const cnsMap = new Map<string, number>();
    for (let r = 1; r < galValues.length; r++) {
        const cns = String(galValues[r][idxGAL_CNS] || "").trim();
        if (cns) cnsMap.set(cns, r);
    }

    //Percorrer as linhas de SINAN (pular cabeçalho)
    for (let r = 1; r < sinanData.length; r++) {
        const linha = sinanData[r];
        const atual = linha[idxDT_COL_1];

        // só processa se DT_COL_1 estiver vazio ou nulo
        if (atual !== null && atual !== "") continue;

        // tenta localizar na gal por nome
        const nome = String(linha[idxNM_PACIENT] || "").trim().toUpperCase();
        const cns = String(linha[idxID_CNS_SUS] || "").trim();
        let galRow: number | undefined;

        // busca exata por nome na coluna B
        if (nome) {
            galRow = galValues.findIndex((g, i) =>
                i > 0 && String(g[idxGAL_PACIENTE] || "").trim().toUpperCase() === nome
            );
        }

        // não encontrou por nome, tenta buscar por CNS via Map
        if ((galRow === undefined || galRow < 1) && cns) {
            if (cnsMap.has(cns)) {
                galRow = cnsMap.get(cns);
            }
        }

        // Se achou uma linha válida em “gal”, pega Dt. Cadastro e escreve em SINAN
        if (galRow !== undefined && galRow > 0) {
            const dtCadastro = galValues[galRow][idxGAL_DT_CADAST];
            if (dtCadastro != null && dtCadastro !== "") {
                sinan.getCell(r, idxDT_COL_1).setValue(dtCadastro);
                console.log(`Linha ${r}: preenchido DT_COL_1 = ${dtCadastro}`);
                continue;
            }
        }
    }

    // atualizando os valores da planilha sinan após pegar dados do gal
    sinanData = sinan.getUsedRange().getValues();
    cabecalhos = sinanData[0];
    dados = sinanData.slice(1);

    // Filtro 1: Ano, Data
    const filtros: {
        tipo: string,
        inicio: string | number | boolean | Date,
        fim: string | number | boolean | Date,
        ativo: boolean
    }[] = [];

    const tipos = ["Ano", "Data"];
    for (let i = 0; i < tipos.length; i++) {
        const linha = 3 + i;
        const tipo = tipos[i];
        const ativo = indicadores.getRange(`O${linha}`).getValue() === true;

        let inicio: string | number | boolean | Date = indicadores.getRange(`I${linha}`).getValue();
        let fim: string | number | boolean | Date = indicadores.getRange(`L${linha}`).getValue();

        if (tipo === "Data") {
            const diaIni = indicadores.getRange("I4").getValue();
            const mesIni = indicadores.getRange("J4").getValue();
            const anoIni = indicadores.getRange("K4").getValue();
            const diaFim = indicadores.getRange("L4").getValue();
            const mesFim = indicadores.getRange("M4").getValue();
            const anoFim = indicadores.getRange("N4").getValue();

            inicio = new Date(Number(anoIni), Number(mesIni) - 1, Number(diaIni));
            fim = new Date(Number(anoFim), Number(mesFim) - 1, Number(diaFim));
        }

        filtros.push({ tipo, inicio, fim, ativo });
    }

    console.log("Filtros de intervalo:", JSON.stringify(filtros));

    // Filtro 2: CRS horizontal R2:AI3
    const crsSelecao = indicadores.getRange("R2:AI2").getValues()[0];
    const crsCodigos = indicadores.getRange("R3:AI3").getValues()[0];

    const crsSelecionadas: string[] = [];
    for (let i = 0; i < crsSelecao.length; i++) {
        if (crsSelecao[i] === true) {
            crsSelecionadas.push(String(crsCodigos[i]));
        }
    }

    const usarFiltroCRS = crsSelecionadas.length > 0;
    console.log(`Filtro CRS ativo: ${usarFiltroCRS}, CRS selecionadas: ${crsSelecionadas.join(", ")}`);

    // Obter CRS por município da planilha "procv"
    const mapaCRS = new Map<string, string>();
    const procvData = procv.getUsedRange().getValues();

    for (let linha of procvData.slice(1)) {
        const codIBGE = linha[0]?.toString().trim();
        const crs = linha[2]?.toString().trim();
        if (codIBGE && crs) {
            mapaCRS.set(codIBGE, crs);
        }
    }

    console.log(`Total de municípios mapeados: ${mapaCRS.size}`);

    // Função para aplicar filtros
    const filtrar = (linha: (string | number | boolean)[]): boolean => {
        for (const filtro of filtros) {
            if (!filtro.ativo) continue;

            switch (filtro.tipo) {
                case "Ano":
                    const ano = Number(linha[idxNU_ANO]);
                    if (ano < filtro.inicio || ano > filtro.fim) return false;
                    break;

                case "Data":
                    const dataNum = Number(linha[idxDT_SIN_PRI]);
                    const data = new Date(Math.round((dataNum - 25569) * 86400 * 1000));
                    if (data < (filtro.inicio as Date) || data > (filtro.fim as Date)) return false;
                    break;
            }
        }

        if (usarFiltroCRS) {
            const codMun = String(linha[idxID_MN_RESI]);
            const codNot = String(linha[idxID_MUNICIP]);
            let crs = mapaCRS.get(codMun);
            if (!crs || !crsSelecionadas.includes(crs)){
              crs = mapaCRS.get(codNot);
                if (!crs || !crsSelecionadas.includes(crs)) {
                    return false;
                }  
            }
        }

        return true;
    };

    // Contar notificações válidas
    const notificacoesFiltradas = dados.filter((linha: (string | number | boolean)[]) => filtrar(linha));
    const totalNotificacoes = notificacoesFiltradas.length;

    console.log(`Total de notificações válidas após filtro: ${totalNotificacoes}`);

    // Contar casos investigados em até 48h
    let investigadosEm48h = 0;

    notificacoesFiltradas.forEach((linha, idxLinha) => {
        const dtNotificNum = Number(linha[idxDT_NOTIFIC]);
        const dtInvestNum = Number(linha[idxDT_INVEST]);
        const diffDias = dtInvestNum - dtNotificNum;

        if (diffDias >= 0 && diffDias <= 2) {
            investigadosEm48h++;
        }
    });

    // Notificações com coleta antes de 30 dias da data do exantema
    let coleta30dias = 0;

    notificacoesFiltradas.forEach((linha, idxLinha) => {
        const dtCol = Number(linha[idxDT_COL_1]);
        const dtExant = Number(linha[idxDT_INICIO_]);
        let diffDias = dtCol - dtExant;

        if (diffDias < 30) {
            coleta30dias++;
        }
    });


    // total de encerrados laboratoriais
    let encerradosLab = 0;

    notificacoesFiltradas.forEach((linha, idxLinha) => {
        const criterio = linha[idxCRITERIO];
        const classifin = linha[idxCLASSI_FIN];
        
        if (classifin == 3 && criterio == 1) {
            encerradosLab++;
        }
    });

    // ==========================================================
    //                *INVESTIGAÇÃO ADEQUADA*
    // 1 - possui data de notificação
    // 2 - possui data de investigação
    // 3 - investigado em 48h (dt_invest - dt_notific)
    // 4 - possui CS_VAC
    //  4a. se nu_idade > 3002 : cs_vac >= 1 && dt_dose_n !== null
    //  4b. else - cs_vac e dt_dose_n pode ser null
    // 5 - possui DT_INICIO_
    // 6 - ID_TOSSE; ID_CORIZA; ID_CONJUNT; ID_ATRALG e ID_GANGLIOS (todos devem ser diferentes de 8, 9 e nulo)
    // 7 - possui DT_COL_1 
    // 8 - possui CS_VACINAL
    // 9 - possui CLASSI_FIN
    // ==========================================================

    interface InvestigacaoValida {
        index: number;           // índice no array notificacoesFiltradas
        notificacao: string;     // valor de NU_NOTIFIC
        motivos?: string[];      // para debug (ou omitido se não houver motivos)
    }

    interface InvestigacaoInadequada {
        /** índice no array de notificações */
        index: number;
        /** valor de NU_NOTIFIC para fácil referência */
        notificacao: string;
        /** lista de todos os motivos que impediram a adequação */
        motivos: string[];
    }

    const investigacoesAdequadas: InvestigacaoValida[] = [];
    const investigacoesInadequadas: InvestigacaoInadequada[] = [];

    notificacoesFiltradas.forEach((linha, idxLinha) => {
        const motivos: string[] = [];
    
        // — 1) Data de notificação presente?
        if (linha[idxDT_NOTIFIC] == "") {
            motivos.push("falta DT_NOTIFIC");
        }
        
        // — 2) Data de investigação presente?
        if (linha[idxDT_INVEST] == "") {
            motivos.push("falta DT_INVEST");
        }

        // — 3) Investigado em mais de 48h?
        const diffDias = Number(linha[idxDT_INVEST]) - Number(linha[idxDT_NOTIFIC]);
        if (!(diffDias >= 0 && diffDias <= 2)) {
            motivos.push(`investigado em ${diffDias} dias`);
        }

        // — 4) Verifica CS_VACINA e DT_DOSE_N conforme idade
        const idade = Number(linha[idxNU_IDADE]);
        const csVacina = Number(linha[idxCS_VACINA]);
        const dtDoseN = linha[idxDT_DOSE_N];

        if (idade > 4001) {
            // 4a) se >4001: exige ao menos 1 dose e data de dose
            if (!(csVacina >= 1 && dtDoseN != "")) {
                motivos.push("idade>3002 sem cs_vacina>=1 ou sem dt_dose_n");
            }
        }
        // 4b) caso contrário: não exige nada extra

        // — 5) Possui DT_INICIO_?
        if (linha[idxDT_INICIO_] == "") {
            motivos.push("falta DT_INICIO_");
        }

        // — 6) Sinais/sintomas válidos (≠8, ≠9 e ≠null)
        const sintomas = [
            { nome: "ID_TOSSE", idx: idxID_TOSSE },
            { nome: "ID_CORIZA", idx: idxID_CORIZA },
            { nome: "ID_CONJUNT", idx: idxID_CONJUNT },
            { nome: "ID_ARTRALG", idx: idxID_ARTRALG },
            { nome: "ID_GANGLIOS", idx: idxID_GANGLIOS }
        ];

        for (const s of sintomas) {
            const v = linha[s.idx];
            if (v === "" || v === null || v === 8 || v === 9) {
                motivos.push(`sintoma ${s.nome} inválido: ${v}`);
            }
        }

        // — 7) Possui DT_COL_1?
        if (linha[idxDT_COL_1] == "") {
            motivos.push("falta DT_COL_1");
        }

        // — 8) Possui CS_VACINAL?
        if (linha[idxCS_VACINAL] == "") {
            motivos.push("falta CS_VACINAL");
        }

        // — 9) Possui CLASSI_FIN?
        if (linha[idxCLASSI_FIN] == "") {
            motivos.push("falta CLASSI_FIN");
        }

        // =================================================================
        // Se chegou aqui, TODOS os critérios foram atendidos → registra
        // =================================================================

        if (motivos.length === 0) {
            // passou em todos os 9 critérios
            investigacoesAdequadas.push({
                index: idxLinha,
                notificacao: String(linha[idxNU_NOTIFIC])
            });
        } else {
            // falhou em pelo menos um critério
            investigacoesInadequadas.push({
                index: idxLinha,
                notificacao: String(linha[idxNU_NOTIFIC]),
                motivos
            });
        }
    });

    console.log(`Adequadas:   ${investigacoesAdequadas.length}`);
    console.log(`Inadequadas: ${investigacoesInadequadas.length}`);

    investigacoesInadequadas.forEach(item => {
        console.log(
            `#${item.index} (notificação ${item.notificacao}) — motivos: ${item.motivos.join("; ")}`
        );
    });

//-----------------------------------------------------------------------------
    const coberturaData = cobertura.getUsedRange().getValues();
    const linhaMes = coberturaData[1];
    const linhaTipo = coberturaData[2];

    const pad2 = (n: number) => String(n).padStart(2, "0");
    const mesStrPT: Record<string, string> = {
        "jan": "01", "fev": "02", "mar": "03", "abr": "04", "mai": "05", "jun": "06",
        "jul": "07", "ago": "08", "set": "09", "out": "10", "nov": "11", "dez": "12"
    };

    const parseMesRawToYYYYMM = (mesRaw: string | number): string => {
        if (typeof mesRaw === "number") {
            const d = new Date(Math.round((mesRaw - 25569) * 86400 * 1000));
            return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
        }
        if (typeof mesRaw === "string") {
            const s = mesRaw.trim().toLowerCase();
            if (s.includes("/")) {
                const [mStr, yy] = s.split("/").map(p => p.trim());
                const mm = mesStrPT[mStr] ?? "01";
                const yyyy = yy.length === 2 ? Number(yy) + 2000 : Number(yy);
                if (!isNaN(yyyy)) return `${yyyy}-${mm}`;
            }
            if (s.includes("-")) {
                const [yyyy, mm] = s.split("-").map(p => p.trim());
                const yNum = Number(yyyy);
                const mNum = Number(mm);
                if (!isNaN(yNum) && !isNaN(mNum)) return `${yNum}-${pad2(mNum)}`;
            }
        }
        return "";
    };

    const mapaMeses: { [yyyyMM: string]: number[] } = {};
    for (let col = 2; col < linhaTipo.length; col++) {
        if (linhaTipo[col] === "Cobertura Vacinal") {
            let chave = parseMesRawToYYYYMM(Number(linhaMes[col]));
            if (typeof linhaMes[col] === "string") {
                chave = parseMesRawToYYYYMM(String(linhaMes[col]));
            }
            if (!chave) continue;
            if (!mapaMeses[chave]) mapaMeses[chave] = [];
            mapaMeses[chave].push(col);
        }
    }

    const mesesEncontrados = Object.keys(mapaMeses).sort((a, b) =>
        new Date(a + "-01").getTime() - new Date(b + "-01").getTime()
    );

    const filtrosData = (() => {
        const filtroData = filtros.find(f => f.tipo === "Data" && f.ativo);
        return {
            inicio: filtroData?.inicio as Date,
            fim: filtroData?.fim as Date
        };
    })();

    const maxDisponivel = new Date(mesesEncontrados[mesesEncontrados.length - 1] + "-01");
    let mesesSelecionados: string[] = [];

    if (!filtrosData.inicio || !filtrosData.fim) {
        mesesSelecionados = mesesEncontrados;
    } else {
        const inicioFiltro = new Date(filtrosData.inicio.getFullYear(), filtrosData.inicio.getMonth(), 1);
        const fimFiltro = new Date(filtrosData.fim.getFullYear(), filtrosData.fim.getMonth(), 1);
        mesesSelecionados = mesesEncontrados.filter(m => {
            const d = new Date(m + "-01").getTime();
            return d >= inicioFiltro.getTime() && d <= fimFiltro.getTime();
        });
    }

    const coberturaPorMunicipio = new Map<string, number>();
    let linhasProcessadas = 0;
    let linhasComValores = 0;

    for (let i = 3; i < coberturaData.length; i++) {
        const linha = coberturaData[i];
        const codMun = String(linha[1] ?? "").trim();
        if (!codMun) continue;

        const crs = mapaCRS.get(codMun);
        if (usarFiltroCRS && (!crs || !crsSelecionadas.includes(crs))) continue;

        linhasProcessadas++;
        const valores: number[] = [];

        for (const m of mesesSelecionados) {
            const cols = mapaMeses[m] ?? [];
            for (const c of cols) {
                const v = linha[c];
                let num: number | null = null;
                if (typeof v === "number" && Number.isFinite(v)) {
                    num = v;
                } else if (typeof v === "string") {
                    const parsed = parseFloat(v.replace(",", "."));
                    if (!isNaN(parsed)) num = parsed;
                }
                if (num !== null) valores.push(num);
            }
        }

        if (valores.length > 0) {
            const soma = valores.reduce((acc, n) => acc + n, 0);
            const media = soma / valores.length;
            coberturaPorMunicipio.set(codMun, media);
            linhasComValores++;
        }
    }

    let totalMunicipios95 = 0;
    coberturaPorMunicipio.forEach((media) => {
        if (media >= 95) totalMunicipios95++;
    });

    indicadores.getRange("D6").setValue(totalMunicipios95);
    indicadores.getRange("E6").setValue(coberturaPorMunicipio.size);

    // Escrever resultados
    indicadores.getRange("D4").setValue(totalNotificacoes);
    indicadores.getRange("E8").setValue(totalNotificacoes);
    indicadores.getRange("E10").setValue(totalNotificacoes);
    indicadores.getRange("E16").setValue(totalNotificacoes);
    indicadores.getRange("E20").setValue(totalNotificacoes);
    indicadores.getRange("D8").setValue(investigadosEm48h);
    indicadores.getRange("D10").setValue(coleta30dias);
    indicadores.getRange("D16").setValue(encerradosLab);
    indicadores.getRange("D20").setValue(investigacoesAdequadas.length);

    console.log("Resultados escritos nas células.");
}
