const express = require("express");
const cors = require("cors");
const XLSX = require("xlsx");
const path = require("path");
const https = require("https");
const session = require("express-session");
const dotenv = require("dotenv");

dotenv.config({
    path: path.resolve(__dirname, "../.env")
});

const app = express();

const PORT = process.env.PORT || 3000;


// ==========================================
// FRONTEND
// ==========================================

const frontendPath =
    path.resolve(
        __dirname,
        "../frontend"
    );


// ==========================================
// GOOGLE SHEETS
// ==========================================

const GOOGLE_SHEET_ID =
    "1THzBqid-z3yXWQr_Ef9N6HseQPSG-2SU3bE2laq5Bzo";


// ==========================================
// SEGURANÇA
// ==========================================

const APP_PASSWORD_BASE =
    process.env.APP_PASSWORD_BASE;

const SESSION_SECRET =
    process.env.SESSION_SECRET;


if (
    !APP_PASSWORD_BASE ||
    !SESSION_SECRET
) {

    console.error(
        "ERRO: APP_PASSWORD_BASE ou SESSION_SECRET não configurados no .env"
    );

    process.exit(1);

}


// ==========================================
// CONFIGURAÇÕES
// ==========================================

app.set(
    "trust proxy",
    1
);

app.use(
    cors({
        origin: true,
        credentials: true
    })
);

app.use(
    express.json()
);

app.use(
    session({
        name: "investimentoshub.sid",

        secret:
            SESSION_SECRET,

        resave:
            false,

        saveUninitialized:
            false,

        cookie: {

            httpOnly:
                true,

            sameSite:
                "lax",

            secure:
                process.env.NODE_ENV ===
                "production",

            maxAge:
                1000 *
                60 *
                60 *
                24 *
                31

        }
    })
);


// ==========================================
// DATA / SENHA DO MÊS
// ==========================================

function obterMesBrasil() {

    return new Intl
        .DateTimeFormat(
            "pt-BR",
            {
                timeZone:
                    "America/Sao_Paulo",

                month:
                    "2-digit"
            }
        )
        .format(
            new Date()
        );

}


function obterSenhaAtual() {

    return (
        APP_PASSWORD_BASE +
        obterMesBrasil()
    );

}


// ==========================================
// AUTENTICAÇÃO
// ==========================================

function autenticado(req) {

    const mesAtual =
        obterMesBrasil();


    return (
        req.session &&
        req.session.autenticado === true &&
        req.session.mesLogin ===
            mesAtual
    );

}


function exigirAutenticacao(
    req,
    res,
    next
) {

    if (
        autenticado(req)
    ) {

        return next();

    }


    res.status(401).json({

        sucesso:
            false,

        autenticado:
            false,

        erro:
            "Não autenticado."

    });

}


// ==========================================
// ROTAS DE LOGIN
// ==========================================

app.get(
    "/api/auth/status",
    (req, res) => {

        res.json({

            sucesso:
                true,

            autenticado:
                autenticado(req)

        });

    }
);


app.post(
    "/api/auth/login",
    (req, res) => {

        const senhaInformada =
            String(
                req.body?.senha ||
                ""
            );


        const senhaAtual =
            obterSenhaAtual();


        if (
            senhaInformada !==
            senhaAtual
        ) {

            return res
                .status(401)
                .json({

                    sucesso:
                        false,

                    autenticado:
                        false,

                    erro:
                        "Senha incorreta."

                });

        }


        req.session.regenerate(
            erro => {

                if (erro) {

                    console.error(
                        "Erro ao criar sessão:",
                        erro
                    );

                    return res
                        .status(500)
                        .json({

                            sucesso:
                                false,

                            erro:
                                "Não foi possível iniciar a sessão."

                        });

                }


                req.session.autenticado =
                    true;

                req.session.mesLogin =
                    obterMesBrasil();


                req.session.save(
                    erroSalvar => {

                        if (
                            erroSalvar
                        ) {

                            console.error(
                                "Erro ao salvar sessão:",
                                erroSalvar
                            );

                            return res
                                .status(500)
                                .json({

                                    sucesso:
                                        false,

                                    erro:
                                        "Não foi possível salvar a sessão."

                                });

                        }


                        res.json({

                            sucesso:
                                true,

                            autenticado:
                                true

                        });

                    }
                );

            }
        );

    }
);


app.post(
    "/api/auth/logout",
    (req, res) => {

        if (
            !req.session
        ) {

            return res.json({

                sucesso:
                    true

            });

        }


        req.session.destroy(
            erro => {

                if (erro) {

                    console.error(
                        "Erro ao encerrar sessão:",
                        erro
                    );

                    return res
                        .status(500)
                        .json({

                            sucesso:
                                false,

                            erro:
                                "Não foi possível encerrar a sessão."

                        });

                }


                res.clearCookie(
                    "investimentoshub.sid"
                );


                res.json({

                    sucesso:
                        true

                });

            }
        );

    }
);


// ==========================================
// FUNÇÕES AUXILIARES
// ==========================================

function valorPreenchido(
    valor
) {

    return (
        valor !== null &&
        valor !== undefined &&
        String(valor).trim() !== ""
    );

}


function normalizarTexto(
    texto
) {

    if (
        !valorPreenchido(
            texto
        )
    ) {

        return "";

    }


    return String(texto)
        .normalize("NFD")
        .replace(
            /[\u0300-\u036f]/g,
            ""
        )
        .trim()
        .toUpperCase()
        .replace(
            /\s+/g,
            "_"
        );

}


function obterValorCampo(
    linha,
    nomesPossiveis
) {

    const mapa = {};


    Object.keys(
        linha
    ).forEach(
        chave => {

            mapa[
                normalizarTexto(
                    chave
                )
            ] =
                linha[chave];

        }
    );


    for (
        const nome
        of nomesPossiveis
    ) {

        const chave =
            normalizarTexto(
                nome
            );


        if (
            Object.prototype
                .hasOwnProperty
                .call(
                    mapa,
                    chave
                )
        ) {

            return mapa[
                chave
            ];

        }

    }


    return null;

}


function numero(
    valor
) {

    if (
        valor === null ||
        valor === undefined ||
        valor === ""
    ) {

        return 0;

    }


    if (
        typeof valor ===
        "number"
    ) {

        return valor;

    }


    let texto =
        String(valor)
            .trim()
            .replace(
                /R\$/gi,
                ""
            )
            .replace(
                /\s/g,
                ""
            );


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
                    .replace(
                        /\./g,
                        ""
                    )
                    .replace(
                        ",",
                        "."
                    );

        } else {

            texto =
                texto.replace(
                    /,/g,
                    ""
                );

        }

    } else if (
        texto.includes(",")
    ) {

        texto =
            texto.replace(
                ",",
                "."
            );

    }


    texto =
        texto.replace(
            /[^0-9.-]/g,
            ""
        );


    const convertido =
        Number(texto);


    return Number.isFinite(
        convertido
    )
        ? convertido
        : 0;

}


function linhaPossuiDados(
    linha
) {

    return Object
        .values(
            linha
        )
        .some(
            valor =>
                valorPreenchido(
                    valor
                )
        );

}


// ==========================================
// FILTRO DE LINHAS REAIS
// ==========================================

function linhaValidaPorAba(
    nomeAba,
    linha
) {

    if (
        nomeAba ===
        "MOV_RENDIMENTOS"
    ) {

        return (
            valorPreenchido(
                obterValorCampo(
                    linha,
                    ["DATA"]
                )
            ) &&
            valorPreenchido(
                obterValorCampo(
                    linha,
                    ["ATIVO"]
                )
            )
        );

    }


    if (
        nomeAba ===
        "MOV_INVESTIMENTOS"
    ) {

        return (
            valorPreenchido(
                obterValorCampo(
                    linha,
                    ["DATA_OPERACAO"]
                )
            ) &&
            valorPreenchido(
                obterValorCampo(
                    linha,
                    [
                        "OPERACAO",
                        "OPERAÇÃO"
                    ]
                )
            ) &&
            valorPreenchido(
                obterValorCampo(
                    linha,
                    ["ATIVO"]
                )
            )
        );

    }


    if (
        nomeAba ===
        "MOV_SAQUES"
    ) {

        return (
            valorPreenchido(
                obterValorCampo(
                    linha,
                    ["DATA"]
                )
            ) &&
            numero(
                obterValorCampo(
                    linha,
                    ["VALOR"]
                )
            ) !== 0
        );

    }


    if (
        nomeAba ===
        "CARTEIRA" ||
        nomeAba ===
        "COTIZACAO"
    ) {

        return valorPreenchido(
            obterValorCampo(
                linha,
                ["ATIVO"]
            )
        );

    }


    return linhaPossuiDados(
        linha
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
        (
            resolve,
            reject
        ) => {

            if (
                redirecionamentos >
                5
            ) {

                return reject(
                    new Error(
                        "Muitos redirecionamentos ao acessar o Google Sheets."
                    )
                );

            }


            https
                .get(
                    url,
                    response => {

                        if (
                            response.statusCode >=
                                300 &&
                            response.statusCode <
                                400 &&
                            response.headers
                                .location
                        ) {

                            const novaUrl =
                                new URL(
                                    response
                                        .headers
                                        .location,
                                    url
                                )
                                    .toString();


                            response.resume();


                            return baixarArquivo(
                                novaUrl,
                                redirecionamentos +
                                    1
                            )
                                .then(resolve)
                                .catch(reject);

                        }


                        if (
                            response.statusCode !==
                            200
                        ) {

                            response.resume();


                            return reject(
                                new Error(
                                    `Google Sheets retornou HTTP ${response.statusCode}`
                                )
                            );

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
                type:
                    "buffer",

                cellDates:
                    true
            }
        );


    const dados = {};


    workbook
        .SheetNames
        .forEach(
            nomeAba => {

                const planilha =
                    workbook
                        .Sheets[
                            nomeAba
                        ];


                const linhasBrutas =
                    XLSX.utils
                        .sheet_to_json(
                            planilha,
                            {
                                defval:
                                    null,

                                raw:
                                    false
                            }
                        );


                dados[
                    nomeAba
                ] =
                    linhasBrutas
                        .filter(
                            linha =>
                                linhaValidaPorAba(
                                    nomeAba,
                                    linha
                                )
                        );

            }
        );


    return dados;

}


// ==========================================
// API PRINCIPAL PROTEGIDA
// ==========================================

app.get(
    "/api/investimentos",
    exigirAutenticacao,
    async (
        req,
        res
    ) => {

        try {

            const dados =
                await lerGoogleSheets();


            res.json({

                sucesso:
                    true,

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
                    ] || []

            });

        } catch (
            erro
        ) {

            console.error(
                "Erro ao carregar investimentos:",
                erro
            );


            res
                .status(500)
                .json({

                    sucesso:
                        false,

                    erro:
                        erro.message

                });

        }

    }
);


// ==========================================
// TESTE PROTEGIDO
// ==========================================

app.get(
    "/api/teste",
    exigirAutenticacao,
    (
        req,
        res
    ) => {

        res.json({

            sistema:
                "InvestimentosHub",

            status:
                "online",

            fonteDados:
                "Google Sheets"

        });

    }
);


// ==========================================
// FRONTEND
// ==========================================

app.use(
    express.static(
        frontendPath
    )
);


// ==========================================
// ROTA FINAL - EXPRESS 5
// ==========================================

app.get(
    "/{*splat}",
    (
        req,
        res
    ) => {

        res.sendFile(
            path.join(
                frontendPath,
                "index.html"
            )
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
            "Google Sheets conectado"
        );

        console.log(
            "Autenticação ativada"
        );

        console.log(
            "================================="
        );

    }
);