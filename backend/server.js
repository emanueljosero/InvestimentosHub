const express = require("express");
const cors = require("cors");
const XLSX = require("xlsx");
const path = require("path");
const https = require("https");

const app = express();

const PORT = process.env.PORT || 3000;


// ==========================================
// FRONTEND
// ==========================================

const frontendPath = path.resolve(
    __dirname,
    "../frontend"
);


// ==========================================
// GOOGLE SHEETS
// ==========================================

const GOOGLE_SHEET_ID =
    "1THzBqid-z3yXWQr_Ef9N6HseQPSG-2SU3bE2laq5Bzo";


// ==========================================
// CONFIGURAÇÕES
// ==========================================

app.use(cors());
app.use(express.json());
app.use(express.static(frontendPath));


// ==========================================
// FUNÇÕES AUXILIARES
// ==========================================

function valorPreenchido(valor) {

    return (
        valor !== null &&
        valor !== undefined &&
        String(valor).trim() !== ""
    );

}


function normalizarTexto(texto) {

    if (!valorPreenchido(texto)) {
        return "";
    }

    return String(texto)
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .trim()
        .toUpperCase()
        .replace(/\s+/g, "_");

}


function obterValorCampo(
    linha,
    nomesPossiveis
) {

    const mapa = {};

    Object.keys(linha).forEach(
        chave => {

            mapa[
                normalizarTexto(chave)
            ] = linha[chave];

        }
    );


    for (const nome of nomesPossiveis) {

        const chave =
            normalizarTexto(nome);

        if (
            Object.prototype.hasOwnProperty.call(
                mapa,
                chave
            )
        ) {

            return mapa[chave];

        }

    }

    return null;

}


function numero(valor) {

    if (
        valor === null ||
        valor === undefined ||
        valor === ""
    ) {

        return 0;

    }


    if (typeof valor === "number") {

        return valor;

    }


    let texto =
        String(valor)
            .trim()
            .replace(/R\$/gi, "")
            .replace(/\s/g, "");


    if (
        texto.includes(",") &&
        texto.includes(".")
    ) {

        const ultimaVirgula =
            texto.lastIndexOf(",");

        const ultimoPonto =
            texto.lastIndexOf(".");


        if (
            ultimaVirgula >
            ultimoPonto
        ) {

            texto =
                texto
                    .replace(/\./g, "")
                    .replace(",", ".");

        } else {

            texto =
                texto.replace(/,/g, "");

        }

    } else if (
        texto.includes(",")
    ) {

        texto =
            texto.replace(",", ".");

    }


    texto =
        texto.replace(
            /[^0-9.-]/g,
            ""
        );


    const convertido =
        Number(texto);


    return Number.isFinite(convertido)
        ? convertido
        : 0;

}


function arredondar(valor) {

    return Math.round(
        (valor + Number.EPSILON) * 100
    ) / 100;

}


function linhaPossuiDados(linha) {

    return Object.values(linha).some(
        valor => valorPreenchido(valor)
    );

}


// ==========================================
// LIMPEZA DAS ABAS
// ==========================================

function limparLinhasPorAba(
    nomeAba,
    linhas
) {

    if (!Array.isArray(linhas)) {
        return [];
    }


    // ======================================
    // MOV_RENDIMENTOS
    // ======================================

    if (
        nomeAba ===
        "MOV_RENDIMENTOS"
    ) {

        return linhas.filter(
            linha => {

                const data =
                    obterValorCampo(
                        linha,
                        ["DATA"]
                    );

                const ativo =
                    obterValorCampo(
                        linha,
                        ["ATIVO"]
                    );


                return (
                    valorPreenchido(data) &&
                    valorPreenchido(ativo)
                );

            }
        );

    }


    // ======================================
    // MOV_INVESTIMENTOS
    // ======================================

    if (
        nomeAba ===
        "MOV_INVESTIMENTOS"
    ) {

        return linhas.filter(
            linha => {

                const data =
                    obterValorCampo(
                        linha,
                        ["DATA_OPERACAO"]
                    );

                const operacao =
                    obterValorCampo(
                        linha,
                        [
                            "OPERACAO",
                            "OPERAÇÃO"
                        ]
                    );

                const ativo =
                    obterValorCampo(
                        linha,
                        ["ATIVO"]
                    );


                return (
                    valorPreenchido(data) &&
                    valorPreenchido(operacao) &&
                    valorPreenchido(ativo)
                );

            }
        );

    }


    // ======================================
    // MOV_SAQUES
    // ======================================

    if (
        nomeAba ===
        "MOV_SAQUES"
    ) {

        return linhas.filter(
            linha => {

                const data =
                    obterValorCampo(
                        linha,
                        ["DATA"]
                    );

                const valor =
                    obterValorCampo(
                        linha,
                        ["VALOR"]
                    );


                return (
                    valorPreenchido(data) &&
                    numero(valor) !== 0
                );

            }
        );

    }


    // ======================================
    // CARTEIRA
    // ======================================

    if (
        nomeAba ===
        "CARTEIRA"
    ) {

        return linhas.filter(
            linha => {

                const ativo =
                    obterValorCampo(
                        linha,
                        ["ATIVO"]
                    );

                return valorPreenchido(
                    ativo
                );

            }
        );

    }


    // ======================================
    // COTIZACAO
    // ======================================

    if (
        nomeAba ===
        "COTIZACAO"
    ) {

        return linhas.filter(
            linha => {

                const ativo =
                    obterValorCampo(
                        linha,
                        ["ATIVO"]
                    );

                return valorPreenchido(
                    ativo
                );

            }
        );

    }


    return linhas.filter(
        linhaPossuiDados
    );

}


// ==========================================
// DOWNLOAD GOOGLE SHEETS
// ==========================================

function baixarArquivo(
    url,
    redirecionamentos
) {

    return new Promise(
        (resolve, reject) => {

            if (
                redirecionamentos > 5
            ) {

                reject(
                    new Error(
                        "Muitos redirecionamentos ao acessar o Google Sheets."
                    )
                );

                return;

            }


            https
                .get(
                    url,
                    response => {

                        if (
                            response.statusCode >= 300 &&
                            response.statusCode < 400 &&
                            response.headers.location
                        ) {

                            const novaUrl =
                                new URL(
                                    response.headers.location,
                                    url
                                ).toString();


                            response.resume();


                            baixarArquivo(
                                novaUrl,
                                redirecionamentos + 1
                            )
                                .then(resolve)
                                .catch(reject);


                            return;

                        }


                        if (
                            response.statusCode !== 200
                        ) {

                            response.resume();


                            reject(
                                new Error(
                                    `Google Sheets retornou HTTP ${response.statusCode}`
                                )
                            );


                            return;

                        }


                        const chunks = [];


                        response.on(
                            "data",
                            chunk => {

                                chunks.push(
                                    chunk
                                );

                            }
                        );


                        response.on(
                            "end",
                            () => {

                                resolve(
                                    Buffer.concat(
                                        chunks
                                    )
                                );

                            }
                        );


                        response.on(
                            "error",
                            reject
                        );

                    }
                )
                .on(
                    "error",
                    reject
                );

        }
    );

}


// ==========================================
// LEITURA GOOGLE SHEETS
// ==========================================

async function lerGoogleSheets() {

    const url =
        `https://docs.google.com/spreadsheets/d/${GOOGLE_SHEET_ID}/export?format=xlsx`;


    console.log(
        "Acessando Google Sheets..."
    );


    const buffer =
        await baixarArquivo(
            url,
            0
        );


    const workbook =
        XLSX.read(
            buffer,
            {
                type: "buffer",
                cellDates: true
            }
        );


    const resultado = {};
    const estruturas = {};


    workbook.SheetNames.forEach(
        nomeAba => {

            const planilha =
                workbook.Sheets[
                    nomeAba
                ];


            const linhasBrutas =
                XLSX.utils.sheet_to_json(
                    planilha,
                    {
                        defval: null,
                        raw: false
                    }
                );


            resultado[nomeAba] =
                limparLinhasPorAba(
                    nomeAba,
                    linhasBrutas
                );


            estruturas[nomeAba] =
                linhasBrutas.length
                    ? Object.keys(
                        linhasBrutas[0]
                    )
                    : [];

        }
    );


    return {

        nomesAbas:
            workbook.SheetNames,

        dados:
            resultado,

        estruturas

    };

}


// ==========================================
// API - PLANILHA COMPLETA
// ==========================================

app.get(
    "/api/google",
    async (req, res) => {

        try {

            const resultado =
                await lerGoogleSheets();


            res.json({

                sucesso: true,

                sistema:
                    "InvestimentosHub",

                origem:
                    "Google Sheets",

                planilha:
                    GOOGLE_SHEET_ID,

                abas:
                    resultado.nomesAbas,

                dados:
                    resultado.dados

            });

        } catch (erro) {

            console.error(
                "Erro ao acessar Google Sheets:",
                erro
            );


            res.status(500).json({

                sucesso: false,

                erro:
                    erro.message

            });

        }

    }
);


// ==========================================
// API - DIAGNÓSTICO
// ==========================================

app.get(
    "/api/diagnostico",
    async (req, res) => {

        try {

            const resultado =
                await lerGoogleSheets();


            const diagnostico = {};


            resultado.nomesAbas.forEach(
                nomeAba => {

                    diagnostico[
                        nomeAba
                    ] = {

                        linhas:
                            resultado
                                .dados[
                                nomeAba
                            ]?.length || 0,

                        campos:
                            resultado
                                .estruturas[
                                nomeAba
                            ] || []

                    };

                }
            );


            res.json({

                sucesso: true,

                sistema:
                    "InvestimentosHub",

                planilha:
                    GOOGLE_SHEET_ID,

                totalAbas:
                    resultado
                        .nomesAbas
                        .length,

                diagnostico

            });

        } catch (erro) {

            res.status(500).json({

                sucesso: false,

                erro:
                    erro.message

            });

        }

    }
);


// ==========================================
// API - VALIDAÇÃO FINANCEIRA
// ==========================================

app.get(
    "/api/validacao",
    async (req, res) => {

        try {

            const resultado =
                await lerGoogleSheets();


            const dados =
                resultado.dados;


            const rendimentos =
                dados[
                    "MOV_RENDIMENTOS"
                ] || [];


            const investimentos =
                dados[
                    "MOV_INVESTIMENTOS"
                ] || [];


            const saques =
                dados[
                    "MOV_SAQUES"
                ] || [];


            const carteira =
                dados[
                    "CARTEIRA"
                ] || [];


            // ==================================
            // RENDIMENTOS
            // ==================================

            let rendimentosRecebidos = 0;
            let rendimentosAReceber = 0;
            let irrfTotal = 0;

            const statusEncontrados = {};


            rendimentos.forEach(
                linha => {

                    const statusOriginal =
                        obterValorCampo(
                            linha,
                            ["STATUS"]
                        );


                    const status =
                        normalizarTexto(
                            statusOriginal
                        );


                    const valorLiquido =
                        numero(
                            obterValorCampo(
                                linha,
                                [
                                    "VALOR_LIQ",
                                    "VALOR LIQ",
                                    "VALOR_LIQUIDO",
                                    "VALOR LIQUIDO"
                                ]
                            )
                        );


                    const irrf =
                        numero(
                            obterValorCampo(
                                linha,
                                [
                                    "VALOR_IRRF",
                                    "VALOR IRRF"
                                ]
                            )
                        );


                    irrfTotal +=
                        irrf;


                    const chaveStatus =
                        status || "SEM_STATUS";


                    if (
                        !statusEncontrados[
                            chaveStatus
                        ]
                    ) {

                        statusEncontrados[
                            chaveStatus
                        ] = {

                            registros: 0,
                            valor: 0

                        };

                    }


                    statusEncontrados[
                        chaveStatus
                    ].registros += 1;


                    statusEncontrados[
                        chaveStatus
                    ].valor +=
                        valorLiquido;


                    // --------------------------------
                    // REGRA OFICIAL:
                    //
                    // somente A RECEBER fica fora dos
                    // rendimentos realizados.
                    //
                    // todo o restante é histórico
                    // efetivamente realizado.
                    // --------------------------------

                    if (
                        status.includes(
                            "A_RECEBER"
                        ) ||
                        status ===
                        "RECEBER"
                    ) {

                        rendimentosAReceber +=
                            valorLiquido;

                    } else {

                        rendimentosRecebidos +=
                            valorLiquido;

                    }

                }
            );


            // ==================================
            // REINVESTIMENTOS
            // ==================================

            let reinvestido = 0;


            investimentos.forEach(
                linha => {

                    const operacao =
                        normalizarTexto(
                            obterValorCampo(
                                linha,
                                [
                                    "OPERACAO",
                                    "OPERAÇÃO"
                                ]
                            )
                        );


                    if (
                        operacao ===
                        "REINVESTIMENTO"
                    ) {

                        reinvestido +=
                            numero(
                                obterValorCampo(
                                    linha,
                                    [
                                        "CUSTO_TOTAL",
                                        "VALOR_TOTAL"
                                    ]
                                )
                            );

                    }

                }
            );


            // ==================================
            // SAQUES
            // ==================================

            let totalSaques = 0;


            saques.forEach(
                linha => {

                    totalSaques +=
                        numero(
                            obterValorCampo(
                                linha,
                                ["VALOR"]
                            )
                        );

                }
            );


            // ==================================
            // CARTEIRA
            // ==================================

            let patrimonio = 0;
            let valorAcoes = 0;
            let valorFiis = 0;


            carteira.forEach(
                linha => {

                    const tipo =
                        normalizarTexto(
                            obterValorCampo(
                                linha,
                                ["TIPO"]
                            )
                        );


                    const valorAtual =
                        numero(
                            obterValorCampo(
                                linha,
                                [
                                    "VALOR_ATUAL",
                                    "VALOR ATUAL"
                                ]
                            )
                        );


                    patrimonio +=
                        valorAtual;


                    if (
                        tipo === "ACAO"
                    ) {

                        valorAcoes +=
                            valorAtual;

                    }


                    if (
                        tipo === "FII"
                    ) {

                        valorFiis +=
                            valorAtual;

                    }

                }
            );


            const saldoCalculado =
                rendimentosRecebidos -
                reinvestido -
                totalSaques;


            // Arredonda também os status
            Object.keys(
                statusEncontrados
            ).forEach(
                status => {

                    statusEncontrados[
                        status
                    ].valor =
                        arredondar(
                            statusEncontrados[
                                status
                            ].valor
                        );

                }
            );


            res.json({

                sucesso: true,


                registros: {

                    rendimentos:
                        rendimentos.length,

                    investimentos:
                        investimentos.length,

                    carteira:
                        carteira.length,

                    saques:
                        saques.length

                },


                rendimentos: {

                    recebidos:
                        arredondar(
                            rendimentosRecebidos
                        ),

                    aReceber:
                        arredondar(
                            rendimentosAReceber
                        ),

                    irrf:
                        arredondar(
                            irrfTotal
                        )

                },


                movimentacaoRendimentos: {

                    reinvestido:
                        arredondar(
                            reinvestido
                        ),

                    saques:
                        arredondar(
                            totalSaques
                        ),

                    saldoCalculado:
                        arredondar(
                            saldoCalculado
                        )

                },


                patrimonio: {

                    total:
                        arredondar(
                            patrimonio
                        ),

                    acoes:
                        arredondar(
                            valorAcoes
                        ),

                    fiis:
                        arredondar(
                            valorFiis
                        )

                },


                diagnosticoStatusRendimentos:
                    statusEncontrados

            });

        } catch (erro) {

            console.error(
                "Erro na validação:",
                erro
            );


            res.status(500).json({

                sucesso: false,

                erro:
                    erro.message

            });

        }

    }
);


// ==========================================
// API - BASES PRINCIPAIS
// ==========================================

app.get(
    "/api/investimentos",
    async (req, res) => {

        try {

            const resultado =
                await lerGoogleSheets();


            const dados =
                resultado.dados;


            res.json({

                sucesso: true,

                origem:
                    "Google Sheets",

                MOV_RENDIMENTOS:
                    dados[
                        "MOV_RENDIMENTOS"
                    ] || [],

                MOV_INVESTIMENTOS:
                    dados[
                        "MOV_INVESTIMENTOS"
                    ] || [],

                CARTEIRA:
                    dados[
                        "CARTEIRA"
                    ] || [],

                MOV_SAQUES:
                    dados[
                        "MOV_SAQUES"
                    ] || [],

                RESUMO_RENDIMENTOS:
                    dados[
                        "RESUMO_RENDIMENTOS"
                    ] || [],

                INICIO:
                    dados[
                        "INICIO"
                    ] || []

            });

        } catch (erro) {

            res.status(500).json({

                sucesso: false,

                erro:
                    erro.message

            });

        }

    }
);


// ==========================================
// TESTE
// ==========================================

app.get(
    "/teste",
    (req, res) => {

        res.json({

            sistema:
                "InvestimentosHub",

            status:
                "online",

            fonteDados:
                "Google Sheets",

            planilha:
                GOOGLE_SHEET_ID

        });

    }
);


// ==========================================
// ROTA PRINCIPAL
// ==========================================

app.get(
    "/",
    (req, res) => {

        const indexPath =
            path.join(
                frontendPath,
                "index.html"
            );


        res.sendFile(
            indexPath,
            erro => {

                if (
                    erro &&
                    !res.headersSent
                ) {

                    res.status(200).send(`
                        <h1>InvestimentosHub</h1>

                        <p>
                            Backend online.
                        </p>

                        <p>
                            Frontend ainda não criado.
                        </p>

                        <p>
                            <a href="/teste">
                                Testar servidor
                            </a>
                        </p>

                        <p>
                            <a href="/api/diagnostico">
                                Diagnóstico
                            </a>
                        </p>

                        <p>
                            <a href="/api/validacao">
                                Validação financeira
                            </a>
                        </p>

                        <p>
                            <a href="/api/investimentos">
                                Bases principais
                            </a>
                        </p>
                    `);

                }

            }
        );

    }
);


// ==========================================
// INICIAR SERVIDOR
// ==========================================

app.listen(
    PORT,
    "0.0.0.0",
    () => {

        console.log(
            "================================="
        );

        console.log(
            "InvestimentosHub iniciado!"
        );

        console.log(
            `Porta: ${PORT}`
        );

        console.log(
            "Fonte de dados: Google Sheets"
        );

        console.log(
            "================================="
        );

    }
);