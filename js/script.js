const firebaseConfig = {
  apiKey: "AIzaSyDJgTjFtq7WXPZlKmMQ_c6H8vVoZTI4JaM",
  authDomain: "medicoes-dnit.firebaseapp.com",
  databaseURL: "https://medicoes-dnit-default-rtdb.firebaseio.com",
  projectId: "medicoes-dnit",
  storageBucket: "medicoes-dnit.firebasestorage.app",
  messagingSenderId: "458189906562",
  appId: "1:458189906562:web:4149641ef4dfcc7786ca9b"
};

firebase.initializeApp(firebaseConfig);
const database = firebase.database();
const auth = firebase.auth();

const REF_CONTRATOS = 'execucao_financeira/contratos';
const REF_CONFIG = 'execucao_financeira/config';
const REF_USUARIOS = 'usuarios';
const REF_MEDICOES = 'execucao_financeira/medicoes_sei';
const REF_HISTORICO = 'execucao_financeira/historico';

let MESES = [
    '2024-12', '2025-01', '2025-02', '2025-03', '2025-04', '2025-05',
    '2025-06', '2025-07', '2025-08', '2025-09', '2025-10', '2025-11',
    '2025-12', '2026-01', '2026-02', '2026-03', '2026-04', '2026-05',
    '2026-06', '2026-07', '2026-08', '2026-09'
];

let MESES_VISIVEIS = [...MESES];

const XLSX_CONFIG = {
    aba: 'Execução Financeira',
    linhaInicio: 11,
    linhaFim: null,
    colunaUL: 0, colunaContrato: 1, colunaBR: 2, colunaServico: 3,
    colunaFiscal: 4, colunaContratada: 5, colunaSituacao: 6,
    colunaKM: 7, colunaVigencia: 8, colunaServicos: 9,
    colunaUltimaMedLancada: 10, colunaMesUltimaMedLancada: 11,
    colunaUltimaMedPaga: 12, colunaMesUltimaMedPaga: 13,
    colunaSaldoEmpenho: 18,
    linhaCabecalho: 8,
    colunaInicioFixa: 28,
    colunaLimite: 25,
    colunasIgnorar: [29, 41, 42], maxColunasVazias: 3
};

const XLSX_CONFIG_MEDICOES = {
    aba: 'Medições SEI', linhaInicio: 2, colContrato: 0,
    colNumMedicao: 1, colProcPagamento: 2, colProcSuporte: 3
};

const DADOS_BASE = [
    { id: 'c_397_2024', ul: 'SOBRAL', contrato: '397/2024', br: '222', km: '0,00 ao 2,50;0,00 ao 3,80; 122,90 ao 227,91', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'Insttale Engenharia Ltda', situacao: 'Ativo', vigencia: '', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_347_2024', ul: 'SOBRAL', contrato: '347/2024', br: '222;403', km: '404 - 124,70 ao 149,50; 222 - 227,90 ao 347,60', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'COSAMPA Projetos e Construções', situacao: 'Ativo', vigencia: '', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_404_2023', ul: 'SOBRAL', contrato: '404/2023', br: '222,402,403', km: 'Circunscriçao da UL SOBRAL', fiscal: '', servico: 'BR Legal', servicos: '', contratada: 'Consórcio Ceará Via Segura', situacao: 'Ativo', vigencia: '01/12/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_250_2026', ul: 'FORTALEZA', contrato: '250/2026', br: '402;403', km: '402 - 175,70 ao 302,70; 403 - 0,00 ao 6,70 - 0,00 ao 28,20', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'Vanguarda Construções e Serviçõs de Conservação Viária LTDA', situacao: 'Ativo', vigencia: '29/09/2029', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_175_2025', ul: 'ICÓ', contrato: '175/2025', br: '116;226', km: '116 - 287,90 ao 426,20; 226 - 66,30 ao 77,70 e 29,10 ao 56,90', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'LCM Construção e Comércio S/A', situacao: 'Ativo', vigencia: '07/09/2027', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_236_2025', ul: 'ICÓ', contrato: '236/2025', br: '116', km: '116 - 426,20 ao 551,40', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'LCM Construção e Comércio S/A', situacao: 'Concluído', vigencia: '05/10/2027', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_235_2025', ul: 'ICÓ', contrato: '235/2025', br: '230', km: '230 - 0,00 ao 6,70 e 19,70 ao 115,90', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'Insttale Engenharia Ltda', situacao: 'Ativo', vigencia: '06/10/2027', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_039_2026', ul: 'ICÓ', contrato: '039/2026', br: '116', km: '116 - 528,95 ao 528,98', fiscal: '', servico: 'Obra de Emergência', servicos: '', contratada: 'FFX Engenharia e Serviços LTDA', situacao: 'Ativo', vigencia: '24/11/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_424_2023', ul: 'ICÓ', contrato: '424/2023', br: '116;226;230', km: 'Circunscriçao da UL ICÓ', fiscal: '', servico: 'BR Legal', servicos: '', contratada: 'ESSE Eng. Sinal. Serv. Especiais Ltda', situacao: 'Ativo', vigencia: '01/12/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_688_2022', ul: 'FORTALEZA', contrato: '688/2022', br: '116', km: '116 - 0,00 ao 0,70 e 1,00 ao 54,00', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'Insttale Engenharia Ltda', situacao: 'Ativo', vigencia: '04/07/2024', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_505_2024', ul: 'FORTALEZA', contrato: '505/2024', br: '020', km: '020 - 432,90 ao 308,80', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'ESSE Eng. Sinal. Serv. Especiais Ltda', situacao: 'Aguardando', vigencia: '', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_092_2024', ul: 'FORTALEZA', contrato: '092/2024', br: '222', km: '223 - 0,00 ao 11,20 e 0,00 ao 3,80 e 0,00 ao 122,20', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'Insttale Engenharia Ltda', situacao: 'Ativo', vigencia: '', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_124_2026', ul: 'FORTALEZA', contrato: '124/2026', br: '122', km: '122 - 5,00 ao 155,10', fiscal: '', servico: '', servicos: '', contratada: 'Insttale Engenharia Ltda', situacao: 'Ativo', vigencia: '25/08/2029', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_240_2024', ul: 'FORTALEZA', contrato: '240/2024', br: '122', km: '123 - 5,00 ao 98,00', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'LCM Construção e Comércio S/A', situacao: 'Ativo', vigencia: '23/09/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_372_2023', ul: 'FORTALEZA', contrato: '372/2023', br: '116;020;222', km: 'Circunscriçao da UL FORTALEZA', fiscal: '', servico: 'BR Legal', servicos: '', contratada: 'ESSE Eng. Sinal. Serv. Especiais Ltda', situacao: 'Ativo', vigencia: '01/12/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_542_2026', ul: 'FORTALEZA', contrato: '542/2026', br: '116', km: '116 - 14,20 ao 114,410 e 0,00 ao 0,70 e 0,00 ao 2,30', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'CCL - Construtora Capital LTDA', situacao: 'Cadastrado', vigencia: '20/01/2030', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_515_2022', ul: 'RUSSAS', contrato: '515/2022', br: '116', km: '116 - 0,00 ao 2,30 (Chorozinho) e 54,00 ao 161,40', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'Insttale Engenharia Ltda', situacao: 'Ativo', vigencia: '27/09/2027', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_385_2021', ul: 'RUSSAS', contrato: '385/2021', br: '116;437', km: '437 - 0,00 ao 48,50; 116 - 161,90 ao 287,90', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'LCM Construção e Comércio S/A', situacao: 'Ativo', vigencia: '09/08/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_413_2021', ul: 'RUSSAS', contrato: '413/2021', br: '304', km: '304 - 0,00 ao 100,80', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'Insttale Engenharia Ltda', situacao: 'Ativo', vigencia: '11/08/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_040_2026', ul: 'RUSSAS', contrato: '040/2026', br: '116;122', km: 'ENTR BR-116/122  53,43 ao 53,47', fiscal: '', servico: 'Obra de Emergência', servicos: '', contratada: 'Edro Engenharia LTDA', situacao: 'Ativo', vigencia: '25/11/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_041_2026', ul: 'RUSSAS', contrato: '041/2026', br: '116', km: '116 - 1,30 ao 2,30', fiscal: '', servico: 'Obra de Emergência', servicos: '', contratada: 'Edro Engenharia LTDA', situacao: 'Ativo', vigencia: '10/11/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_421_2023', ul: 'RUSSAS', contrato: '421/2023', br: '116;304;122;437', km: 'Circunscriçao da UL RUSSAS', fiscal: '', servico: 'BR Legal', servicos: '', contratada: 'ESSE Eng. Sinal. Serv. Especiais Ltda', situacao: 'Ativo', vigencia: '01/12/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_331_2026', ul: 'RUSSAS', contrato: '331/2026', br: '116;304', km: '304 - 0,00 ao 24,96 e 24,96 ao 25,15 e 25,15 ao 69,75 e 69,75 ao 79,50 e 79,50 ao 100,80', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'Insttale Engenharia Ltda', situacao: 'Ativo', vigencia: '19/11/2029', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_508_2024', ul: 'BOA VIAGEM', contrato: '508/2024', br: '226;404', km: '226 - 255,80 ao 339,70 e 348,70 ao 375,70; 404 - 73,20 ao 109,10; 0,00 ao 41,20', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'AL Teixeira Pinheira', situacao: 'Ativo', vigencia: '07/01/2027', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_408_2024', ul: 'BOA VIAGEM', contrato: '408/2024', br: '226', km: '226 - 116,10 ao 255,80', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'CSR - Construções e Serviços Rodoviários Ltda', situacao: 'Ativo', vigencia: '05/12/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_866_2024', ul: 'BOA VIAGEM', contrato: '866/2024', br: '020', km: '020 - 0,00 ao 103,20', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'CivilPav Construções', situacao: 'Ativo', vigencia: '16/05/2027', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_634_2024', ul: 'BOA VIAGEM', contrato: '634/2024', br: '020', km: '020 - 103,20 ao 203,20', fiscal: '', servico: 'Manutenção - PATO', servicos: '', contratada: 'CSR - Construções e Serviços Rodoviários Ltda', situacao: 'Ativo', vigencia: '25/02/2027', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_666_2025', ul: 'BOA VIAGEM', contrato: '666/2025', br: '020', km: '020 - 203,20 ao 308,80', fiscal: '', servico: '', servicos: '', contratada: 'CIVILPAV CONSTRUCOES LTDA', situacao: 'Ativo', vigencia: '31/03/2029', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_043_2026', ul: 'BOA VIAGEM', contrato: '043/2026', br: '226', km: '226 - 114,80 ao 139,80', fiscal: '', servico: 'Obra de Emergência', servicos: '', contratada: 'Edro Engenharia LTDA', situacao: 'Ativo', vigencia: '14/11/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_420_2023', ul: 'BOA VIAGEM', contrato: '420/2023', br: '020;226;405', km: 'Circunscriçao da UL BOA VIAGEM', fiscal: '', servico: 'BR Legal', servicos: '', contratada: 'Consórcio Sinal CE', situacao: 'Ativo', vigencia: '01/12/2026', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 },
    { id: 'c_189_2023', ul: 'SMT', contrato: '189/2023', br: 'TODA MALHA', km: 'Jurisdição da SR/CE', fiscal: '', servico: 'Manutenção - Supervisão', servicos: '', contratada: 'Maia Melo', situacao: 'Ativo', vigencia: '27/02/2027', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0 }
];

DADOS_BASE.forEach(d => { d.valorTotal = d.valorTotal || 0; });

let dados = [], dadosFiltrados = [], modoEdicao = false, dadosCarregados = false, salvando = false, debounceTimers = {};
let arquivoAtual = null, dadosPreview = null, ulAtivaFiltro = 'todas', selecionadosIds = new Set();
let loginManualFeito = false, loginEmProgresso = false, appAbertoPara = null;
let medicoesSEI = [], medicoesFiltradas = [], contratosExpandidos = new Set(), idMedicaoEmEdicao = null;
let historicoAlteracoes = [], historicoFiltrado = [], historicoCarregado = false;
let chartCurvaS = null;
let ordenacaoContratos = { campo: null, direcao: 'asc' };
let mensalCompacta = false;

function toggleExpandirMensal() {
    mensalCompacta = !mensalCompacta;
    const tabela = document.querySelector('.tabela-mensal');
    const btn = document.getElementById('btnToggleMensal');
    if (tabela) tabela.classList.toggle('compacta', mensalCompacta);
    if (btn) btn.textContent = mensalCompacta ? 'Comprimir' : 'Expandir';
    mostrarStatus(mensalCompacta ? 'Tabela compactada' : 'Tabela expandida', 'info');
}

function contratoTemValorNoPeriodo(d, meses) {
    return meses.some(m => {
        const v = (d.mensal && d.mensal[m]) || 0;
        return Math.abs(v) > 0.0001;
    });
}

function limparNomeContrato(nome) {
    if (!nome) return '';
    return String(nome).toUpperCase().replace(/\s+/g, '').trim();
}

/* ============================================================
   AUTENTICAÇÃO
   ============================================================ */
async function fazerLogin(event) {
    if (event) event.preventDefault();
    const btn = document.getElementById('btnLogin');
    const username = document.getElementById('username').value.trim();
    const password = document.getElementById('password_fake').value;
    const errorEl = document.getElementById('loginError');

    if (btn.disabled) return false;

    errorEl.classList.remove('show');
    if (!username || !password) {
        errorEl.textContent = 'Preencha usuário e senha!';
        errorEl.classList.add('show');
        return false;
    }

    btn.disabled = true;
    btn.textContent = 'Entrando...';
    loginEmProgresso = true;

    try {
        await auth.signOut();
        loginManualFeito = true;
        const email = username.includes('@') ? username : username + '@interno.local';
        const cred = await auth.signInWithEmailAndPassword(email, password);
        await abrirAppParaUsuario(cred.user);
        return false;
    } catch (erro) {
        loginManualFeito = false;
        let msg = 'Usuário ou senha incorretos!';
        if (erro.code === 'auth/invalid-login-credentials') {
            msg = 'Usuário ou senha incorretos. Verifique o cadastro no Firebase.';
        }
        errorEl.textContent = msg;
        errorEl.classList.add('show');
        return false;
    } finally {
        loginEmProgresso = false;
        btn.disabled = false;
        btn.textContent = 'Entrar';
    }
}

function toggleSenha(btn) {
    const input = document.getElementById('password_fake');
    if (input.type === 'password') {
        input.type = 'text';
        btn.textContent = 'Ocultar';
    } else {
        input.type = 'password';
        btn.textContent = 'Mostrar';
    }
}

function fazerLogout() {
    if (!confirm('Deseja realmente sair?')) return;
    loginManualFeito = false;
    loginEmProgresso = false;
    appAbertoPara = null;
    auth.signOut().then(() => {
        document.getElementById('appContainer').style.display = 'none';
        document.getElementById('modalTrocaSenha').style.display = 'none';
        document.getElementById('loginOverlay').style.display = 'flex';
        document.getElementById('username').value = '';
        document.getElementById('password_fake').value = '';
        dadosCarregados = false;
        historicoCarregado = false;
    });
}

async function salvarNovaSenha(event) {
    if (event) event.preventDefault();
    const novaSenha = document.getElementById('novaSenha').value;
    const confirmarSenha = document.getElementById('confirmarSenha').value;
    const erroEl = document.getElementById('erroTrocaSenha');

    erroEl.style.display = 'none';
    if (novaSenha.length < 6) {
        erroEl.textContent = 'A senha deve ter pelo menos 6 caracteres.';
        erroEl.style.display = 'block';
        return;
    }
    if (novaSenha !== confirmarSenha) {
        erroEl.textContent = 'As senhas não coincidem.';
        erroEl.style.display = 'block';
        return;
    }

    try {
        const user = auth.currentUser;
        if (!user) return;
        await user.updatePassword(novaSenha);
        const username = user.email.split('@')[0];
        await database.ref(`${REF_USUARIOS}/${username}`).update({ precisaTrocarSenha: false, dataTrocaSenha: new Date().toISOString() });
        alert('Senha atualizada com sucesso! Você será redirecionado.');
        document.getElementById('modalTrocaSenha').style.display = 'none';
        document.getElementById('appContainer').style.display = 'block';
        if (!dadosCarregados) carregarDados();
    } catch (error) {
        erroEl.textContent = 'Erro ao atualizar senha: ' + error.message;
        erroEl.style.display = 'block';
    }
}

auth.onAuthStateChanged(async (user) => {
    if (loginEmProgresso) return;
    if (user && !loginManualFeito) {
        await auth.signOut();
        return;
    }
    if (user) {
        await abrirAppParaUsuario(user);
    } else {
        appAbertoPara = null;
        document.getElementById('appContainer').style.display = 'none';
        document.getElementById('modalTrocaSenha').style.display = 'none';
        document.getElementById('loginOverlay').style.display = 'flex';
        document.getElementById('usuarioNomeHeader').textContent = '-';
        dadosCarregados = false;
        historicoCarregado = false;
    }
});

async function abrirAppParaUsuario(user) {
    if (appAbertoPara === user.uid) return;
    appAbertoPara = user.uid;
    const username = user.email.split('@')[0];

    document.getElementById('loginOverlay').style.display = 'none';
    document.getElementById('appContainer').style.display = 'none';
    document.getElementById('modalTrocaSenha').style.display = 'none';

    try {
        if (username !== 'dev1') {
            const snapshot = await database.ref(`${REF_USUARIOS}/${username}`).once('value');
            const userData = snapshot.val();
            if (!userData) {
                await database.ref(`${REF_USUARIOS}/${username}`).set({ precisaTrocarSenha: true, primeiroAcesso: new Date().toISOString() });
            }
            if (!userData || userData.precisaTrocarSenha === true) {
                document.getElementById('modalTrocaSenha').style.display = 'flex';
                document.getElementById('usuarioNome').textContent = username;
                document.getElementById('usernameTroca').value = username;
                return;
            }
        }
        document.getElementById('appContainer').style.display = 'block';
        document.getElementById('usuarioNome').textContent = username;
        document.getElementById('usuarioNomeHeader').textContent = username;
        if (!dadosCarregados) carregarDados();
    } catch (error) {
        document.getElementById('appContainer').style.display = 'block';
        if (!dadosCarregados) carregarDados();
    }
}

/* ============================================================
   UTILITÁRIOS
   ============================================================ */
function formatarMoeda(v) { return (!v && v !== 0) ? 'R$ 0,00' : Number(v).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }); }
function formatarMoedaCurta(v) {
    if (!v && v !== 0) return 'R$ 0';
    const n = Number(v), abs = Math.abs(n);
    if (abs >= 1000000) return 'R$ ' + (n / 1000000).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' mi';
    if (abs >= 1000) return 'R$ ' + (n / 1000).toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + ' mil';
    return formatarMoeda(n);
}
const NOMES_MES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
function rotuloMes(m) { const [a, mm] = m.split('-'); return { nome: NOMES_MES[parseInt(mm, 10) - 1] || mm, ano: a }; }
function formatarNumeroInput(v) { return (!v && v !== 0) ? '0,00' : Number(v).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
function parseNumero(str) {
    if (typeof str === 'number') return str;
    if (!str) return 0;
    let s = String(str).trim();
    if (s.includes(',') && s.includes('.')) s = s.replace(/\./g, '').replace(',', '.');
    else if (s.includes(',')) s = s.replace(',', '.');
    return parseFloat(s) || 0;
}
function getBadgeClass(s) {
    if (!s) return 'badge-cancelado';
    const l = s.toLowerCase();
    if (l.includes('ativo')) return 'badge-ativo';
    if (l.includes('concluído')) return 'badge-concluido';
    if (l.includes('aguardando')) return 'badge-aguardando';
    return 'badge-cancelado';
}
function mostrarStatus(msg, tipo) {
    const el = document.getElementById('saveStatus');
    if (!el) return;
    el.textContent = msg; el.className = 'save-status';
    if (tipo === 'erro') el.classList.add('erro');
    else if (tipo === 'info') el.classList.add('info');
    el.style.display = 'block';
    clearTimeout(el._timeout);
    el._timeout = setTimeout(() => { el.style.display = 'none'; }, 3000);
}

function formatarDataBR(date) { return String(date.getDate()).padStart(2, '0') + '/' + String(date.getMonth() + 1).padStart(2, '0') + '/' + date.getFullYear(); }
function formatarMesAno(date) {
    const meses = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
    return `${meses[date.getMonth()]}/${String(date.getFullYear()).slice(2)}`;
}
function parseDataExcel(valor) {
    if (!valor && valor !== 0) return '';
    if (valor instanceof Date && !isNaN(valor)) return formatarDataBR(valor);
    if (typeof valor === 'number' && valor > 1 && valor < 100000) {
        try {
            const data = XLSX.SSF.parse_date_code(valor);
            if (data && data.y && data.m && data.d) return `${String(data.d).padStart(2, '0')}/${String(data.m).padStart(2, '0')}/${data.y}`;
        } catch (e) { }
    }
    const s = String(valor).trim();
    if (!s) return '';
    let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (m) return `${String(m[1]).padStart(2, '0')}/${String(m[2]).padStart(2, '0')}/${m[3]}`;
    m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return `${String(m[3]).padStart(2, '0')}/${String(m[2]).padStart(2, '0')}/${m[1]}`;
    m = s.match(/^([a-zç]{3,})[\-\/](\d{2,4})$/i);
    if (m) {
        const mapMeses = { jan: '01', fev: '02', mar: '03', abr: '04', mai: '05', jun: '06', jul: '07', ago: '08', set: '09', out: '10', nov: '11', dez: '12', janeiro: '01', fevereiro: '02', março: '03', abril: '04', maio: '05', junho: '06', julho: '07', agosto: '08', setembro: '09', outubro: '10', novembro: '11', dezembro: '12' };
        const nomeMes = m[1].toLowerCase();
        if (mapMeses[nomeMes]) return `${mapMeses[nomeMes]}/${m[2].length === 2 ? '20' + m[2] : m[2]}`;
    }
    return s;
}
function parseMesAnoExcel(valor) {
    if (!valor && valor !== 0) return '';
    if (valor instanceof Date && !isNaN(valor)) return formatarMesAno(valor);
    if (typeof valor === 'number' && valor > 1 && valor < 100000) {
        try {
            const data = XLSX.SSF.parse_date_code(valor);
            if (data && data.y && data.m) {
                const meses = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
                return `${meses[data.m - 1]}/${String(data.y).slice(2)}`;
            }
        } catch (e) { }
    }
    const s = String(valor).trim();
    if (!s) return '';
    let m = s.match(/^([a-zç]{3,})[\-\/](\d{2,4})$/i);
    if (m) {
        const mapMeses = { jan: '01', fev: '02', mar: '03', abr: '04', mai: '05', jun: '06', jul: '07', ago: '08', set: '09', out: '10', nov: '11', dez: '12' };
        const nomeMes = m[1].toLowerCase().substring(0, 3);
        if (mapMeses[nomeMes]) return `${nomeMes}/${m[2].length === 2 ? m[2] : m[2].slice(-2)}`;
    }
    m = s.match(/^\d{1,2}\/(\d{1,2})\/(\d{4})/);
    if (m) {
        const meses = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
        return `${meses[parseInt(m[1]) - 1]}/${m[2].slice(-2)}`;
    }
    return s;
}
function parseMesDoCabecalho(valor) {
    if (!valor) return null;
    if (valor instanceof Date && !isNaN(valor)) return valor.getFullYear() + '-' + String(valor.getMonth() + 1).padStart(2, '0');
    const s = String(valor).trim();
    if (!s) return null;
    let m = s.match(/^(\d{4})-(\d{1,2})(?:-\d{1,2})?/);
    if (m) {
        const mes = String(parseInt(m[2])).padStart(2, '0');
        if (parseInt(mes) >= 1 && parseInt(mes) <= 12) return m[1] + '-' + mes;
    }
    m = s.match(/^\d{1,2}\/(\d{1,2})\/(\d{4})/);
    if (m) {
        const mes = String(parseInt(m[1])).padStart(2, '0');
        if (parseInt(mes) >= 1 && parseInt(mes) <= 12) return m[2] + '-' + mes;
    }
    m = s.match(/([a-zç]{3,})[\/\s\-]+(\d{2,4})/i);
    if (m) {
        const mapMeses = { jan: '01', fev: '02', mar: '03', abr: '04', mai: '05', jun: '06', jul: '07', ago: '08', set: '09', out: '10', nov: '11', dez: '12', janeiro: '01', fevereiro: '02', março: '03', abril: '04', maio: '05', junho: '06', julho: '07', agosto: '08', setembro: '09', outubro: '10', novembro: '11', dezembro: '12' };
        const mes = mapMeses[m[1].toLowerCase()];
        if (mes) return `${m[2].length === 2 ? '20' + m[2] : m[2]}-${mes}`;
    }
    return null;
}
function gerarMesesPadrao() {
    const meses = []; let ano = 2024, mes = 12;
    for (let i = 0; i < 22; i++) {
        meses.push(ano + '-' + String(mes).padStart(2, '0'));
        mes++; if (mes > 12) { mes = 1; ano++; }
    }
    return meses;
}

/* ============================================================
   CARREGAR DADOS
   ============================================================ */
function carregarDados() {
    if (!auth.currentUser) return;
    mostrarStatus('Carregando...', 'info');
    const finalizar = () => {
        try {
            popularFiltros();
            if (typeof popularFiltrosCurvaS === 'function') popularFiltrosCurvaS();
            aplicarFiltros();
        } catch (e) {
            mostrarStatus('Erro: ' + e.message, 'erro');
        }
    };
    const timeout = setTimeout(() => {
        dados = DADOS_BASE.map(d => ({ ...d, mensal: MESES.reduce((acc, m) => { acc[m] = 0; return acc; }, {}) }));
        dadosCarregados = true; finalizar();
    }, 5000);

    database.ref(REF_CONTRATOS).once('value').then(snapshot => {
        clearTimeout(timeout);
        const val = snapshot.val();
        if (val && Object.keys(val).length > 0) {
            dados = Object.values(val).map(d => {
                if (!d.mensal) d.mensal = {};
                Object.keys(d.mensal).forEach(m => { if (!MESES.includes(m)) MESES.push(m); });
                MESES.forEach(m => { if (d.mensal[m] === undefined) d.mensal[m] = 0; });
                d.ultimaMedLancada = d.ultimaMedLancada || 0; d.mesUltimaMedLancada = d.mesUltimaMedLancada || '';
                d.ultimaMedPaga = d.ultimaMedPaga || 0; d.mesUltimaMedPaga = d.mesUltimaMedPaga || '';
                d.saldoEmpenho = d.saldoEmpenho || 0;
                d.valorTotal = d.valorTotal || 0;
                return d;
            });
            MESES.sort();
            MESES_VISIVEIS = [...MESES];
            dadosCarregados = true; finalizar();
        } else {
            database.ref(`${REF_CONFIG}/baseVazia`).once('value').then(s => {
                if (s.val() === true) { dados = []; dadosCarregados = true; finalizar(); }
                else {
                    dados = DADOS_BASE.map(d => ({ ...d, mensal: MESES.reduce((acc, m) => { acc[m] = 0; return acc; }, {}) }));
                    dadosCarregados = true; finalizar(); salvarDadosFirebase(true);
                }
            });
        }
    }).catch(() => {
        clearTimeout(timeout);
        dados = DADOS_BASE.map(d => ({ ...d, mensal: MESES.reduce((acc, m) => { acc[m] = 0; return acc; }, {}) }));
        dadosCarregados = true; finalizar();
    });
}

function salvarDadosFirebase(silencioso) {
    if (salvando) return;
    salvando = true;
    if (!silencioso) mostrarStatus('Salvando...', 'info');
    const updates = {};
    dados.forEach(d => { updates[`${REF_CONTRATOS}/${d.id}`] = d; });
    updates[`${REF_CONFIG}/ultimaAtualizacao`] = new Date().toISOString();
    updates[`${REF_CONFIG}/usuario`] = auth.currentUser ? auth.currentUser.email : 'desconhecido';
    if (dados.length > 0) updates[`${REF_CONFIG}/baseVazia`] = null;

    database.ref().update(updates)
        .then(() => { salvando = false; mostrarStatus(silencioso ? 'Dados iniciais salvos!' : 'Dados salvos!'); })
        .catch(err => { salvando = false; mostrarStatus('Erro: ' + err.message, 'erro'); });
}
function salvarTodos() { salvarDadosFirebase(false); }
function salvarItemFirebase(id) {
    clearTimeout(debounceTimers[id]);
    debounceTimers[id] = setTimeout(() => {
        const item = dados.find(d => d.id === id);
        if (item) database.ref(`${REF_CONTRATOS}/${id}`).set(item).then(() => mostrarStatus('Salvo!')).catch(err => mostrarStatus('Erro: ' + err.message, 'erro'));
    }, 800);
}

/* ============================================================
   REGISTRO DE HISTÓRICO / AUDITORIA
   ============================================================ */
function registrarHistorico(idContrato, contrato, campo, valorAntigo, valorNovo) {
    if (String(valorAntigo ?? '') === String(valorNovo ?? '')) return;

    const usuario = auth.currentUser
        ? auth.currentUser.email.split('@')[0]
        : 'desconhecido';

    const registro = {
        _id: 'h_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7),
        idContrato: idContrato,
        contrato: contrato,
        campo: campo,
        valorAntigo: valorAntigo ?? '',
        valorNovo: valorNovo ?? '',
        usuario: usuario,
        dataHora: new Date().toISOString()
    };

    historicoAlteracoes.unshift(registro);

    database.ref(`${REF_HISTORICO}/${registro._id}`).set(registro)
        .catch(err => console.warn('Erro ao salvar histórico:', err));

    const modal = document.getElementById('modalHistorico');
    if (modal && modal.classList.contains('open')) {
        aplicarFiltrosHistorico();
    }
}

/* ============================================================
   UPLOAD PLANILHA — SOMENTE CONTRATOS COM FISCAL
   ============================================================ */
function abrirModalUpload() {
    arquivoAtual = null; dadosPreview = null;
    document.getElementById('inputFile').value = '';
    document.getElementById('arquivoInfo').style.display = 'none';
    document.getElementById('previewUpload').style.display = 'none';
    document.getElementById('resultadoUpload').innerHTML = '';
    const btn = document.getElementById('btnProcessarUpload');
    btn.disabled = true; btn.style.background = '#94a3b8'; btn.textContent = 'Confirmar Importação';
    document.getElementById('modalUpload').classList.add('open');
}
function fecharModalUpload() { document.getElementById('modalUpload').classList.remove('open'); arquivoAtual = null; dadosPreview = null; }
function handleDrop(event) { event.preventDefault(); if (event.dataTransfer.files.length > 0) processarArquivo(event.dataTransfer.files[0]); }
function handleFileSelect(event) { if (event.target.files[0]) processarArquivo(event.target.files[0]); }

function detectarLinhaCabecalho(matriz) {
    for (let i = 0; i < Math.min(matriz.length, 25); i++) {
        const linha = matriz[i] || [];
        for (let j = 0; j < linha.length; j++) {
            const v = String(linha[j] || '').trim().toUpperCase();
            if (v === 'CONTRATO' || v === 'Nº CONTRATO' || v === 'N° CONTRATO' || v === 'N. CONTRATO') {
                return i;
            }
        }
    }
    return XLSX_CONFIG.linhaCabecalho - 1;
}

const ULS_CONHECIDAS = ['SOBRAL', 'ICÓ', 'FORTALEZA', 'RUSSAS', 'BOA VIAGEM', 'SMT'];

function normalizarUL(txt) {
    const base = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim().toUpperCase();
    const t = base(txt).replace(/^UL\b\s*[-:–]?\s*/, '').trim();
    if (!t) return '';
    const conhecida = ULS_CONHECIDAS.find(u => base(u) === t) || ULS_CONHECIDAS.find(u => t.includes(base(u)));
    return conhecida || String(txt).replace(/\s+/g, ' ').replace(/^\s*UL\b\s*[-:–]?\s*/i, '').trim().toUpperCase();
}

function processarArquivo(file) {
    if (!file.name.match(/\.xlsx?$/i)) { alert('Selecione um arquivo .xlsx ou .xls'); return; }
    arquivoAtual = file;
    document.getElementById('arquivoInfo').style.display = 'block';
    document.getElementById('arquivoInfo').innerHTML = `Lendo arquivo...`;

    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array', cellDates: true, cellStyles: true });
            let aba = workbook.Sheets[XLSX_CONFIG.aba];
            if (!aba) {
                const abaSimilar = workbook.SheetNames.find(n => n.toLowerCase().includes('execu') || n.toLowerCase().includes('financeira'));
                if (abaSimilar) aba = workbook.Sheets[abaSimilar];
                else { alert(`Aba "${XLSX_CONFIG.aba}" não encontrada.`); return; }
            }

            const ref = XLSX.utils.decode_range(aba['!ref']);
            const ultimaLinha = ref.e.r;

            const matriz = XLSX.utils.sheet_to_json(aba, {
                header: 1,
                defval: '',
                blankrows: true,
                range: { s: { r: 0, c: 0 }, e: { r: ultimaLinha, c: XLSX_CONFIG.colunaLimite } }
            });

            const merges = aba['!merges'] || [];

            function valorComMescla(rowIdx, colIdx) {
                for (const mg of merges) {
                    if (rowIdx >= mg.s.r && rowIdx <= mg.e.r && colIdx >= mg.s.c && colIdx <= mg.e.c) {
                        const linhaTopo = matriz[mg.s.r] || [];
                        return String(linhaTopo[mg.s.c] || '').trim();
                    }
                }
                const linha = matriz[rowIdx] || [];
                return String(linha[colIdx] || '').trim();
            }

            const idxCabecalho = detectarLinhaCabecalho(matriz);
            MESES = [...MESES];
            const origemDeteccao = `Cabeçalho linha ${idxCabecalho + 1} • Leitura até coluna ${String.fromCharCode(65 + XLSX_CONFIG.colunaLimite)} • Importação exige Fiscal preenchido`;

            const dadosExtraidos = [];
            const linhasIgnoradas = [];
            let ulAtual = '';

            for (let i = idxCabecalho + 1; i <= ultimaLinha; i++) {
                const linha = matriz[i];
                if (!linha) continue;

                const excelRow = i + 1;
                const contratoBruto = String(linha[XLSX_CONFIG.colunaContrato] || '').trim();

                const ulCelula = normalizarUL(valorComMescla(i, XLSX_CONFIG.colunaUL));
                if (ulCelula) ulAtual = ulCelula;

                const fiscalLinha = String(linha[XLSX_CONFIG.colunaFiscal] || '').trim();
                if (!fiscalLinha) {
                    if (contratoBruto) {
                        linhasIgnoradas.push({
                            linha: excelRow,
                            motivo: 'sem fiscal definido',
                            texto: contratoBruto
                        });
                    }
                    continue;
                }

                if (!contratoBruto) continue;
                const contrato = contratoBruto.replace(/\s+/g, '');

                const ulDefinida = ulCelula || ulAtual || 'A DEFINIR';

                const mensal = {};
                MESES.forEach(m => { mensal[m] = 0; });

                dadosExtraidos.push({
                    linha: excelRow, contrato, ul: ulDefinida,
                    br: String(linha[XLSX_CONFIG.colunaBR] || '').trim(),
                    servico: String(linha[XLSX_CONFIG.colunaServico] || '').trim(),
                    fiscal: fiscalLinha,
                    contratada: String(linha[XLSX_CONFIG.colunaContratada] || '').trim(),
                    km: String(linha[XLSX_CONFIG.colunaKM] || '').trim(),
                    vigencia: parseDataExcel(linha[XLSX_CONFIG.colunaVigencia]),
                    servicos: parseDataExcel(linha[XLSX_CONFIG.colunaServicos]),
                    ultimaMedLancada: parseInt(linha[XLSX_CONFIG.colunaUltimaMedLancada]) || 0,
                    mesUltimaMedLancada: parseMesAnoExcel(linha[XLSX_CONFIG.colunaMesUltimaMedLancada]),
                    ultimaMedPaga: parseInt(linha[XLSX_CONFIG.colunaUltimaMedPaga]) || 0,
                    mesUltimaMedPaga: parseMesAnoExcel(linha[XLSX_CONFIG.colunaMesUltimaMedPaga]),
                    saldoEmpenho: parseNumero(linha[XLSX_CONFIG.colunaSaldoEmpenho]),
                    valorTotal: 0,
                    mensal
                });
            }

            if (dadosExtraidos.length === 0) {
                document.getElementById('arquivoInfo').innerHTML = `Nenhum contrato válido encontrado. Todos os contratos precisam ter Fiscal preenchido.`;
            }

            dadosPreview = {
                contratos: dadosExtraidos,
                meses: MESES,
                origem: origemDeteccao,
                linhasIgnoradas
            };
            renderizarPreview(dadosPreview);

            const btn = document.getElementById('btnProcessarUpload');
            btn.disabled = dadosExtraidos.length === 0;
            btn.style.background = dadosExtraidos.length === 0 ? '#94a3b8' : '#2c7a30';
            btn.textContent = `Confirmar Importação (${dadosExtraidos.length} contratos)`;
        } catch (err) { alert('Erro ao ler o arquivo: ' + err.message); }
    };
    reader.readAsArrayBuffer(file);
}

function renderizarPreview(dadosPreviewObj) {
    const wrap = document.getElementById('previewUpload');
    const head = document.getElementById('previewHead');
    const body = document.getElementById('previewBody');
    const { contratos, meses, origem, linhasIgnoradas } = dadosPreviewObj;

    document.getElementById('arquivoInfo').innerHTML =
        `<strong>${arquivoAtual.name}</strong> (${(arquivoAtual.size / 1024).toFixed(1)} KB)<br>
         <strong>Detecção:</strong> ${origem}<br>
         <strong>Meses:</strong> ${meses.length} (valores da planilha ignorados)<br>
         <strong>Contratos válidos:</strong> ${contratos.length}`;

    if (contratos.length === 0) {
        wrap.style.display = 'block'; head.innerHTML = '';
        body.innerHTML = '<tr><td colspan="10" style="text-align:center;padding:12px;color:#dc3545;">Nenhum contrato válido encontrado.</td></tr>';
        return;
    }

    let headHtml = '<tr><th style="padding:6px;">Contrato</th><th style="padding:6px;">UL</th><th style="padding:6px;">BR</th><th style="padding:6px;">Serviço</th><th style="padding:6px;">Fiscal</th><th style="padding:6px;">Contratada</th><th style="padding:6px;">Vigência</th><th style="padding:6px; color:#81c784;">Saldo Empenho</th></tr>';
    head.innerHTML = headHtml;

    body.innerHTML = '';
    contratos.slice(0, 8).forEach(d => {
        let rowHtml = `<tr>
            <td style="padding:5px;text-align:center;border-bottom:1px solid #e2e8f0;font-weight:600;">${d.contrato}</td>
            <td style="padding:5px;text-align:center;border-bottom:1px solid #e2e8f0;font-weight:bold;color:#4496CB;">${d.ul}</td>
            <td style="padding:5px;text-align:center;border-bottom:1px solid #e2e8f0;">${d.br || '-'}</td>
            <td style="padding:5px;text-align:center;border-bottom:1px solid #e2e8f0;">${d.servico || '-'}</td>
            <td style="padding:5px;text-align:center;border-bottom:1px solid #e2e8f0;">${d.fiscal || '-'}</td>
            <td style="padding:5px;text-align:center;border-bottom:1px solid #e2e8f0;">${(d.contratada || '').substring(0, 30)}${(d.contratada || '').length > 30 ? '...' : ''}</td>
            <td style="padding:5px;text-align:center;border-bottom:1px solid #e2e8f0;">${d.vigencia || '-'}</td>
            <td style="padding:5px;text-align:right;border-bottom:1px solid #e2e8f0;font-weight:bold;color:#1b5e20;">${formatarMoeda(d.saldoEmpenho)}</td>
        </tr>`;
        body.innerHTML += rowHtml;
    });

    if (contratos.length > 8) body.innerHTML += `<tr><td colspan="8" style="text-align:center;padding:8px;color:#64748b;font-size:11px;">... e mais ${contratos.length - 8} contratos</td></tr>`;

    if (linhasIgnoradas && linhasIgnoradas.length > 0) {
        body.innerHTML += `<tr><td colspan="8" style="padding:10px 8px;background:#fff7ed;border-top:2px solid #f59e0b;color:#92400e;font-size:11px;">
            <strong>${linhasIgnoradas.length} linha(s) ignorada(s)</strong> (sem fiscal definido):<br>
            ${linhasIgnoradas.slice(0, 8).map(x => `• Linha ${x.linha}: <code>${x.texto}</code> — ${x.motivo}`).join('<br>')}
            ${linhasIgnoradas.length > 8 ? `<br>... e mais ${linhasIgnoradas.length - 8}` : ''}
        </td></tr>`;
    }

    wrap.style.display = 'block';
}

function processarUpload() {
    if (!dadosPreview || dadosPreview.contratos.length === 0) { alert('Nenhum dado para importar.'); return; }
    const resultadoEl = document.getElementById('resultadoUpload');
    resultadoEl.innerHTML = '<span style="color:#7c3aed;">Processando...</span>';

    const { contratos } = dadosPreview;
    let atualizados = 0;
    const criadosBase = [], criadosSemDados = [], updates = {}, detalhes = [];

    contratos.forEach(item => {
        const nomeLimpo = limparNomeContrato(item.contrato);
        let contratoSis = dados.find(d => limparNomeContrato(d.contrato) === nomeLimpo);

        if (!contratoSis) {
            const molde = DADOS_BASE.find(d => limparNomeContrato(d.contrato) === nomeLimpo);
            if (molde) { contratoSis = { ...molde, mensal: {} }; criadosBase.push(item.contrato); }
            else {
                contratoSis = { id: 'c_' + Date.now() + '_' + criadosSemDados.length, ul: 'A DEFINIR', contrato: item.contrato, br: '', servico: '', fiscal: '', contratada: '', km: '', vigencia: '', servicos: '', situacao: 'Ativo', ultimaMedLancada: 0, mesUltimaMedLancada: '', ultimaMedPaga: 0, mesUltimaMedPaga: '', saldoEmpenho: 0, valorTotal: 0, mensal: {} };
                criadosSemDados.push(item.contrato);
            }
            dados.push(contratoSis);
        }

        Object.assign(contratoSis, {
            ul: (item.ul && item.ul !== 'A DEFINIR' ? item.ul : '') || contratoSis.ul || 'A DEFINIR',
            br: item.br || contratoSis.br || '',
            servico: item.servico || contratoSis.servico || '',
            fiscal: item.fiscal || contratoSis.fiscal || '',
            contratada: item.contratada || contratoSis.contratada || '',
            km: item.km || contratoSis.km || '',
            servicos: item.servicos || contratoSis.servicos || '',
            vigencia: String(item.vigencia || '').trim(),
            ultimaMedLancada: parseInt(item.ultimaMedLancada) || 0,
            mesUltimaMedLancada: String(item.mesUltimaMedLancada || '').trim(),
            ultimaMedPaga: parseInt(item.ultimaMedPaga) || 0,
            mesUltimaMedPaga: String(item.mesUltimaMedPaga || '').trim(),
            saldoEmpenho: parseFloat(item.saldoEmpenho) || 0,
            valorTotal: contratoSis.valorTotal || 0
        });

        if (!contratoSis.mensal) contratoSis.mensal = {};
        MESES.forEach(m => {
            if (contratoSis.mensal[m] === undefined) contratoSis.mensal[m] = 0;
        });

        updates[`${REF_CONTRATOS}/${contratoSis.id}`] = contratoSis;
        atualizados++;
        detalhes.push(`${item.contrato} → UL:${contratoSis.ul} | Saldo Emp:${formatarMoeda(contratoSis.saldoEmpenho)}`);

        registrarHistorico(contratoSis.id, contratoSis.contrato, 'IMPORTAÇÃO EXCEL', '', 'Dados de contrato atualizados via planilha');
    });

    updates[`${REF_CONFIG}/baseVazia`] = null;

    if (atualizados === 0) { resultadoEl.innerHTML = `<strong>Nenhum contrato atualizado.</strong>`; return; }

    database.ref().update(updates).then(() => {
        resultadoEl.innerHTML = `<div style="background:#e8f5e9; padding:14px; border-radius:10px; border-left:4px solid #2c7a30; max-height:300px; overflow-y:auto;"><strong>${atualizados} contratos importados!</strong><details style="margin-top:10px;" open><summary style="cursor:pointer; font-weight:600;">Detalhes</summary><div style="margin-top:6px; font-size:11px; font-family:monospace; max-height:200px; overflow-y:auto;">${detalhes.join('<br>')}</div></details></div>`;
        popularFiltros(); if (typeof popularFiltrosCurvaS === 'function') popularFiltrosCurvaS(); aplicarFiltros(); mostrarStatus(`${atualizados} contratos importados!`);
    }).catch(err => { resultadoEl.innerHTML = `<span style="color:#dc3545;">Erro: ${err.message}</span>`; });
}

/* ============================================================
   SELEÇÃO E EXCLUSÃO
   ============================================================ */
function toggleTodosCheckbox() {
    const isChecked = document.getElementById('checkAll').checked;
    document.querySelectorAll('.checkbox-contrato').forEach(cb => { cb.checked = isChecked; cb.dispatchEvent(new Event('change')); });
}
function toggleSelecaoContrato(id, isChecked) {
    if (isChecked) selecionadosIds.add(id); else selecionadosIds.delete(id);
    atualizarBotaoExclusao();
}
function atualizarBotaoExclusao() {
    const btn = document.getElementById('btnExcluirSelecionados'), count = selecionadosIds.size;
    if (count > 0) { btn.disabled = false; btn.style.background = '#dc3545'; btn.textContent = `Excluir Selecionados (${count})`; }
    else { btn.disabled = true; btn.style.background = '#94a3b8'; btn.textContent = `Excluir Selecionados (0)`; }
}
function excluirSelecionados() {
    if (selecionadosIds.size === 0 || !confirm(`Excluir os ${selecionadosIds.size} contratos selecionados?`)) return;
    mostrarStatus(`Excluindo...`, 'info');

    const contratosExcluidos = [...selecionadosIds].map(id => dados.find(d => d.id === id)).filter(Boolean);

    const updates = {};
    selecionadosIds.forEach(id => { updates[`${REF_CONTRATOS}/${id}`] = null; dados = dados.filter(d => d.id !== id); });
    database.ref().update(updates).then(() => {
        contratosExcluidos.forEach(c => {
            registrarHistorico(c.id, c.contrato, 'CONTRATO EXCLUÍDO', c.contrato, 'Removido do sistema');
        });
        selecionadosIds.clear(); document.getElementById('checkAll').checked = false; atualizarBotaoExclusao(); popularFiltros(); if (typeof popularFiltrosCurvaS === 'function') popularFiltrosCurvaS(); aplicarFiltros(); mostrarStatus('Excluídos!');
    }).catch(err => mostrarStatus('Erro: ' + err.message, 'erro'));
}

function excluirContrato(id) {
    const item = dados.find(d => d.id === id); if (!item) return;
    document.getElementById('modalTitle').textContent = 'Excluir Contrato';
    document.getElementById('modalMessage').innerHTML = `Excluir <strong>${item.contrato}</strong> (${item.contratada})?`;
    const btn = document.getElementById('btnConfirmAction');
    btn.textContent = 'Excluir'; btn.onclick = () => confirmarExclusao(id);
    document.getElementById('modalConfirm').classList.add('open');
}
function confirmarExclusao(id) {
    fecharModal(); mostrarStatus('Excluindo...', 'info');
    const item = dados.find(d => d.id === id);
    database.ref(`${REF_CONTRATOS}/${id}`).remove().then(() => {
        dados = dados.filter(d => d.id !== id); selecionadosIds.delete(id); atualizarBotaoExclusao(); popularFiltros(); if (typeof popularFiltrosCurvaS === 'function') popularFiltrosCurvaS(); aplicarFiltros(); mostrarStatus('Excluído!');
        if (item) registrarHistorico(id, item.contrato, 'CONTRATO EXCLUÍDO', item.contrato, 'Removido do sistema');
    }).catch(err => mostrarStatus('Erro: ' + err.message, 'erro'));
}
function fecharModal() { document.getElementById('modalConfirm').classList.remove('open'); }

/* ============================================================
   ADICIONAR CONTRATO
   ============================================================ */
function abrirModalAdicionar() {
    ['addUL', 'addContrato', 'addBR', 'addServico', 'addFiscal', 'addContratada', 'addKM', 'addVigencia', 'addServicos', 'addUltimaMedLancada', 'addMesUltimaMedLancada', 'addUltimaMedPaga', 'addMesUltimaMedPaga', 'addSaldoEmpenho', 'addValorTotal'].forEach(id => document.getElementById(id).value = '');
    document.getElementById('addSituacao').value = 'Ativo';
    document.getElementById('modalAdicionar').classList.add('open');
}
function fecharModalAdicionar() { document.getElementById('modalAdicionar').classList.remove('open'); }
function confirmarAdicionar() {
    const ul = document.getElementById('addUL').value.trim(), contrato = document.getElementById('addContrato').value.trim();
    if (!ul || !contrato) { alert('Preencha UL e Contrato'); return; }

    const novo = {
        id: 'c_' + Date.now(), ul, contrato,
        br: document.getElementById('addBR').value.trim(),
        servico: document.getElementById('addServico').value.trim(),
        fiscal: document.getElementById('addFiscal').value.trim(),
        contratada: document.getElementById('addContratada').value.trim(),
        km: document.getElementById('addKM').value.trim(),
        vigencia: document.getElementById('addVigencia').value.trim(),
        servicos: document.getElementById('addServicos').value.trim(),
        situacao: document.getElementById('addSituacao').value,
        ultimaMedLancada: parseInt(document.getElementById('addUltimaMedLancada').value) || 0,
        mesUltimaMedLancada: document.getElementById('addMesUltimaMedLancada').value.trim(),
        ultimaMedPaga: parseInt(document.getElementById('addUltimaMedPaga').value) || 0,
        mesUltimaMedPaga: document.getElementById('addMesUltimaMedPaga').value.trim(),
        saldoEmpenho: parseNumero(document.getElementById('addSaldoEmpenho').value),
        valorTotal: parseNumero(document.getElementById('addValorTotal').value),
        mensal: MESES.reduce((acc, m) => { acc[m] = 0; return acc; }, {})
    };

    database.ref().update({ [`${REF_CONTRATOS}/${novo.id}`]: novo, [`${REF_CONFIG}/baseVazia`]: null })
        .then(() => {
            dados.push(novo);
            registrarHistorico(novo.id, novo.contrato, 'CONTRATO CRIADO', '', 'Adicionado ao sistema');
            fecharModalAdicionar(); popularFiltros(); if (typeof popularFiltrosCurvaS === 'function') popularFiltrosCurvaS(); aplicarFiltros(); mostrarStatus('Adicionado!');
        })
        .catch(err => mostrarStatus('Erro: ' + err.message, 'erro'));
}

/* ============================================================
   ADICIONAR MÊS
   ============================================================ */
function abrirModalAdicionarMes() {
    const input = document.getElementById('addMesInput');
    const preview = document.getElementById('mesPreview');
    const erro = document.getElementById('erroAdicionarMes');

    let sugestao = '';
    if (MESES.length > 0) {
        const ultimo = MESES[MESES.length - 1];
        const [ano, mes] = ultimo.split('-').map(Number);
        let novoAno = ano, novoMes = mes + 1;
        if (novoMes > 12) { novoMes = 1; novoAno++; }
        sugestao = `${novoAno}-${String(novoMes).padStart(2, '0')}`;
    }
    input.value = sugestao;
    preview.style.display = 'none';
    erro.style.display = 'none';

    document.getElementById('modalAdicionarMes').classList.add('open');
    setTimeout(() => input.focus(), 100);
}
function fecharModalAdicionarMes() {
    document.getElementById('modalAdicionarMes').classList.remove('open');
}
function atualizarPreviewMes() {
    const input = document.getElementById('addMesInput');
    const preview = document.getElementById('mesPreview');
    const erro = document.getElementById('erroAdicionarMes');

    erro.style.display = 'none';
    if (!input.value) { preview.style.display = 'none'; return; }

    const [ano, mes] = input.value.split('-');
    if (MESES.includes(input.value)) {
        preview.style.display = 'none';
        erro.textContent = `O mês ${mes}/${ano} já existe na tabela.`;
        erro.style.display = 'block';
        return;
    }

    const meses = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
    const nomeMes = meses[parseInt(mes) - 1];
    preview.innerHTML = `Será criada a coluna <strong>${nomeMes}/${ano}</strong> com valor <strong>0,00</strong> para todos os <strong>${dados.length}</strong> contratos.`;
    preview.style.display = 'block';
}

document.addEventListener('input', function(e) {
    if (e.target && e.target.id === 'addMesInput') atualizarPreviewMes();
});

function confirmarAdicionarMes() {
    const input = document.getElementById('addMesInput');
    const erro = document.getElementById('erroAdicionarMes');
    const valor = input.value;

    if (!valor) {
        erro.textContent = 'Selecione um mês/ano.';
        erro.style.display = 'block';
        return;
    }
    if (MESES.includes(valor)) {
        erro.textContent = `O mês ${valor} já existe.`;
        erro.style.display = 'block';
        return;
    }

    MESES.push(valor);
    MESES.sort();
    MESES_VISIVEIS = [...MESES];

    const updates = {};
    dados.forEach(d => {
        if (!d.mensal) d.mensal = {};
        d.mensal[valor] = 0;
        updates[`${REF_CONTRATOS}/${d.id}/mensal/${valor}`] = 0;
    });

    database.ref().update(updates).then(() => {
        registrarHistorico('GLOBAL', 'TODOS', 'MÊS ADICIONADO', '', `${valor} adicionado com valor 0,00`);
        fecharModalAdicionarMes();
        aplicarFiltros();
        mostrarStatus(`Mês ${valor} adicionado!`);
    }).catch(err => {
        MESES = MESES.filter(m => m !== valor);
        MESES_VISIVEIS = [...MESES];
        mostrarStatus('Erro: ' + err.message, 'erro');
    });
}

/* ============================================================
   MODO EDIÇÃO / FILTROS / CARDS / KPI
   ============================================================ */
function ativarModoEdicao() {
    modoEdicao = !modoEdicao;
    const btn = document.getElementById('btnEditar');
    btn.textContent = modoEdicao ? 'Desativar Edição' : 'Modo Edição';
    btn.style.background = modoEdicao ? '#2c7a30' : '#e9a23b';
    btn.style.color = modoEdicao ? 'white' : '#1a1a1a';

    const btnMes = document.getElementById('btnAdicionarMes');
    if (btnMes) btnMes.style.display = modoEdicao ? 'inline-flex' : 'none';

    renderizarTabelaContratos(); renderizarTabelaMensal();
    mostrarStatus(modoEdicao ? 'Edição ATIVADA — use "Adicionar Mês" para criar novas colunas' : 'Edição desativada', 'info');
}

function popularFiltros() {
    const ctrs = [...new Set(dados.map(d => d.contratada).filter(Boolean))].sort();
    const brs = [...new Set(dados.map(d => d.br).filter(Boolean))].sort();
    const servs = [...new Set(dados.map(d => d.servico).filter(Boolean))].sort();
    const fiscais = [...new Set(dados.map(d => (d.fiscal || '').trim()).filter(Boolean))].sort();

    const selC = document.getElementById('filtroContratada');
    const selB = document.getElementById('filtroBR');
    const selS = document.getElementById('filtroServico');
    const selF = document.getElementById('filtroFiscal');

    const ctrAt = selC.value, brAt = selB.value, servAt = selS.value;
    const fiscAt = selF ? selF.value : 'todos';

    selC.innerHTML = '<option value="todas">Todas as Empresas</option>' + ctrs.map(c => `<option value="${c}">${c}</option>`).join('');
    selB.innerHTML = '<option value="todas">Todas</option>' + brs.map(b => `<option value="${b}">${b}</option>`).join('');
    selS.innerHTML = '<option value="todos">Todos os Serviços</option>' + servs.map(s => `<option value="${s}">${s}</option>`).join('');

    if (selF) {
        selF.innerHTML = '<option value="todos">Todos os Fiscais</option>' +
            fiscais.map(f => `<option value="${f}">${f}</option>`).join('');
    }

    if (ctrs.includes(ctrAt)) selC.value = ctrAt;
    if (brs.includes(brAt)) selB.value = brAt;
    if (servs.includes(servAt)) selS.value = servAt;
    if (selF && (fiscais.includes(fiscAt) || fiscAt === 'todos')) selF.value = fiscAt;
}

function calcularMesesVisiveis() {
    const dtIni = document.getElementById('filtroDataInicio')?.value || '';
    const dtFim = document.getElementById('filtroDataFim')?.value || '';

    if (!dtIni && !dtFim) {
        MESES_VISIVEIS = [...MESES];
        return;
    }

    const mesIni = dtIni ? dtIni.slice(0, 7) : null;
    const mesFim = dtFim ? dtFim.slice(0, 7) : null;

    MESES_VISIVEIS = MESES.filter(m => {
        if (mesIni && m < mesIni) return false;
        if (mesFim && m > mesFim) return false;
        return true;
    });
}

function atualizarCardsUL() {
    const grid = document.getElementById('ulCardsGrid');
    const uls = [...new Set(dados.map(d => d.ul).filter(Boolean))].sort();
    const sit = document.getElementById('filtroSituacao').value;
    const ctr = document.getElementById('filtroContratada').value;
    const br = document.getElementById('filtroBR').value;
    const serv = document.getElementById('filtroServico').value;
    const fisc = document.getElementById('filtroFiscal')?.value || 'todos';
    grid.innerHTML = '';

    uls.forEach(u => {
        const cs = dados.filter(d => {
            if (d.ul !== u) return false;
            if (sit !== 'todas' && !(d.situacao || '').toLowerCase().includes(sit.toLowerCase())) return false;
            if (ctr !== 'todas' && d.contratada !== ctr) return false;
            if (br !== 'todas' && !(d.br || '').includes(br)) return false;
            if (serv !== 'todos' && d.servico !== serv) return false;
            if (fisc !== 'todos' && (d.fiscal || '').trim() !== fisc) return false;
            return true;
        });
        if (cs.length === 0) return;

        const tMen = cs.reduce((a, d) => a + MESES_VISIVEIS.reduce((s, m) => s + ((d.mensal && d.mensal[m]) || 0), 0), 0);
        const tSal = cs.reduce((a, d) => a + (d.saldoEmpenho || 0), 0);
        const tTot = cs.reduce((a, d) => a + (d.valorTotal || 0), 0);

        const card = document.createElement('div');
        card.className = `ul-card ${ulAtivaFiltro === u ? 'ativo' : ''}`;
        card.onclick = () => { ulAtivaFiltro = (ulAtivaFiltro === u) ? 'todas' : u; aplicarFiltros(); };
        card.innerHTML = `
            <div class="ul-card-title">${u} <span>${cs.length} contratos</span></div>
            <div class="ul-card-info">
                <div class="ul-info-row"><span>Total Mensal:</span><strong>${formatarMoedaCurta(tMen)}</strong></div>
                <div class="ul-info-row"><span>Valor Total:</span><strong>${formatarMoedaCurta(tTot)}</strong></div>
            </div>
            <div class="ul-info-saldo"><div class="label">Saldo Empenho</div><div class="value">${formatarMoedaCurta(tSal)}</div></div>`;
        grid.appendChild(card);
    });
}

function aplicarFiltros() {
    const sit = document.getElementById('filtroSituacao').value;
    const ctr = document.getElementById('filtroContratada').value;
    const br = document.getElementById('filtroBR').value;
    const serv = document.getElementById('filtroServico').value;
    const fisc = document.getElementById('filtroFiscal')?.value || 'todos';

    calcularMesesVisiveis();

    dadosFiltrados = dados.filter(item => {
        if (ulAtivaFiltro !== 'todas' && item.ul !== ulAtivaFiltro) return false;
        if (sit !== 'todas' && !(item.situacao || '').toLowerCase().includes(sit.toLowerCase())) return false;
        if (ctr !== 'todas' && item.contratada !== ctr) return false;
        if (br !== 'todas' && !(item.br || '').includes(br)) return false;
        if (serv !== 'todos' && item.servico !== serv) return false;
        if (fisc !== 'todos' && (item.fiscal || '').trim() !== fisc) return false;
        return true;
    });

    if (ordenacaoContratos.campo) {
        const dir = ordenacaoContratos.direcao === 'asc' ? 1 : -1;
        dadosFiltrados.sort((a, b) => compararPorCampo(a, b, ordenacaoContratos.campo) * dir);
    }

    atualizarCardsUL();
    renderizarTabelaContratos();
    renderizarTabelaMensal();
    atualizarKPI();
}

function limparFiltros() {
    ulAtivaFiltro = 'todas';
    document.getElementById('filtroSituacao').value = 'todas';
    document.getElementById('filtroContratada').value = 'todas';
    document.getElementById('filtroBR').value = 'todas';
    document.getElementById('filtroServico').value = 'todos';
    const selF = document.getElementById('filtroFiscal');
    if (selF) selF.value = 'todos';
    document.getElementById('filtroDataInicio').value = '';
    document.getElementById('filtroDataFim').value = '';
    ordenacaoContratos = { campo: null, direcao: 'asc' };
    atualizarIndicadoresOrdenacao();
    aplicarFiltros();
}

function atualizarKPI() {
    const b = dadosFiltrados;
    const tSal = b.reduce((a, d) => a + (d.saldoEmpenho || 0), 0);
    const tMen = b.reduce((a, d) => a + MESES_VISIVEIS.reduce((s, m) => s + ((d.mensal && d.mensal[m]) || 0), 0), 0);
    const tTot = b.reduce((a, d) => a + (d.valorTotal || 0), 0);

    const periodo = MESES_VISIVEIS.length > 0
        ? `${MESES_VISIVEIS[0]} → ${MESES_VISIVEIS[MESES_VISIVEIS.length - 1]}`
        : 'sem meses no intervalo';

    document.getElementById('totalSelecionado').innerHTML = `
        <span>Contratos: <strong>${b.length}</strong></span>
        <span title="Período filtrado: ${periodo}">Mensal: <strong>${formatarMoeda(tMen)}</strong></span>
        <span>Valor Total: <strong>${formatarMoeda(tTot)}</strong></span>
        <span style="color:#4ade80;">Saldo Empenho: <strong>${formatarMoeda(tSal)}</strong></span>`;
}

/* ============================================================
   TABELAS
   ============================================================ */
function renderizarTabelaContratos() {
    atualizarIndicadoresOrdenacao();
    const tbody = document.getElementById('tabelaContratosBody');
    tbody.innerHTML = '';

    if (dadosFiltrados.length === 0) {
        tbody.innerHTML = '<tr><td colspan="18" style="text-align:center;padding:20px;">Nenhum registro</td></tr>';
        atualizarBotaoExclusao();
        return;
    }

    dadosFiltrados.forEach(d => {
        const row = tbody.insertRow();
        const editClass = modoEdicao ? 'editavel' : '';
        const readonly = modoEdicao ? '' : 'readonly';

        row.insertCell(0).innerHTML = `<input type="checkbox" class="checkbox-contrato" value="${d.id}" ${selecionadosIds.has(d.id) ? 'checked' : ''} onchange="toggleSelecaoContrato('${d.id}', this.checked)">`;
        row.insertCell(1).innerHTML = d.ul || '-';
        row.insertCell(2).innerHTML = d.contrato || '-';
        row.insertCell(3).innerHTML = d.br || '-';
        row.insertCell(4).innerHTML = d.servico || '-';

        const cFiscal = row.insertCell(5);
        if (modoEdicao) {
            cFiscal.innerHTML = `<input type="text" value="${d.fiscal || ''}" class="${editClass}" onchange="atualizarCampo('${d.id}','fiscal',this.value)" style="width:110px;">`;
        } else {
            cFiscal.innerHTML = d.fiscal || '-';
        }

        row.insertCell(6).innerHTML = d.contratada || '-';

        const cSit = row.insertCell(7);
        if (modoEdicao) {
            cSit.innerHTML = `<select onchange="atualizarCampo('${d.id}', 'situacao', this.value)"><option value="Ativo" ${d.situacao === 'Ativo' ? 'selected' : ''}>Ativo</option><option value="Concluído" ${d.situacao === 'Concluído' ? 'selected' : ''}>Concluído</option><option value="Aguardando" ${(d.situacao || '').includes('Aguardando') ? 'selected' : ''}>Aguardando</option><option value="Cancelado" ${d.situacao === 'Cancelado' ? 'selected' : ''}>Cancelado</option><option value="" ${!d.situacao ? 'selected' : ''}>-</option></select>`;
        } else {
            cSit.innerHTML = `<span class="badge ${getBadgeClass(d.situacao)}">${d.situacao || 'N/I'}</span>`;
        }

        const cKM = row.insertCell(8);
        if (modoEdicao) {
            cKM.innerHTML = `<input type="text" value="${d.km || ''}" class="${editClass}" onchange="atualizarCampo('${d.id}','km',this.value)" style="width:110px;">`;
        } else {
            cKM.innerHTML = d.km || '-';
        }

        row.insertCell(9).innerHTML = `<input type="text" value="${d.vigencia || ''}" ${readonly} class="${editClass}" onchange="atualizarCampo('${d.id}','vigencia',this.value)" style="width:90px;" placeholder="DD/MM/AAAA">`;
        row.insertCell(10).innerHTML = `<input type="text" value="${d.servicos || ''}" ${readonly} class="${editClass}" onchange="atualizarCampo('${d.id}','servicos',this.value)" style="width:90px;" placeholder="DD/MM/AAAA">`;
        row.insertCell(11).innerHTML = `<input type="number" value="${d.ultimaMedLancada || 0}" ${readonly} class="${editClass}" onchange="atualizarCampoNumInt('${d.id}','ultimaMedLancada',this.value)" style="width:70px;">`;
        row.insertCell(12).innerHTML = `<input type="text" value="${d.mesUltimaMedLancada || ''}" ${readonly} class="${editClass}" onchange="atualizarCampo('${d.id}','mesUltimaMedLancada',this.value)" style="width:80px;" placeholder="jun/26">`;
        row.insertCell(13).innerHTML = `<input type="number" value="${d.ultimaMedPaga || 0}" ${readonly} class="${editClass}" onchange="atualizarCampoNumInt('${d.id}','ultimaMedPaga',this.value)" style="width:70px;">`;
        row.insertCell(14).innerHTML = `<input type="text" value="${d.mesUltimaMedPaga || ''}" ${readonly} class="${editClass}" onchange="atualizarCampo('${d.id}','mesUltimaMedPaga',this.value)" style="width:80px;" placeholder="mai/26">`;

        const cSal = row.insertCell(15);
        cSal.style.background = '#e8f5e9';
        cSal.style.fontWeight = 'bold';
        cSal.style.color = '#1b5e20';
        cSal.innerHTML = `<input type="text" value="${formatarNumeroInput(d.saldoEmpenho)}" ${readonly} class="${editClass}" onchange="atualizarCampoNum('${d.id}','saldoEmpenho',this.value)" style="width:110px; font-weight:bold; color:#1b5e20; border-color:#81c784;">`;

        const cTot = row.insertCell(16);
        cTot.style.background = '#eff6ff';
        cTot.style.fontWeight = 'bold';
        cTot.style.color = '#1e40af';
        cTot.innerHTML = `<input type="text" value="${formatarNumeroInput(d.valorTotal || 0)}" ${readonly} class="${editClass}" onchange="atualizarCampoNum('${d.id}','valorTotal',this.value)" style="width:110px; font-weight:bold; color:#1e40af; border-color:#93c5fd;">`;

        row.insertCell(17).innerHTML = `
            <button class="acao-btn acao-btn-view" onclick="verDetalhes('${d.id}')" title="Ver detalhes">Ver</button>
            <button class="btn-historico" onclick="abrirModalHistorico('${d.contrato}')" title="Ver histórico">Histórico</button>
            <button class="acao-btn acao-btn-del" onclick="excluirContrato('${d.id}')" title="Excluir">Excluir</button>`;
    });

    atualizarBotaoExclusao();
    document.getElementById('checkAll').checked = dadosFiltrados.length > 0 && dadosFiltrados.every(d => selecionadosIds.has(d.id));
}

function renderizarTabelaMensal() {
    const thead = document.getElementById('tabelaMensalHead');
    const tbody = document.getElementById('tabelaMensalBody');
    const mesesInfo = document.getElementById('mesesInfo');

    let headHtml = '<th class="contrato-cell">Contrato</th><th>UL</th>';
    MESES_VISIVEIS.forEach(m => {
        const { nome, ano } = rotuloMes(m);
        headHtml += `<th class="mes-col"><span class="mes-nome">${nome}</span><span class="mes-ano">${ano}</span></th>`;
    });
    headHtml += '<th>Total</th>';
    thead.innerHTML = headHtml;

    if (mesesInfo) {
        const total = MESES_VISIVEIS.length;
        if (total === 0) {
            mesesInfo.textContent = 'Nenhum mês no intervalo selecionado';
        } else {
            mesesInfo.textContent = `${total} ${total === 1 ? 'mês' : 'meses'} • ${MESES_VISIVEIS[0]} a ${MESES_VISIVEIS[total - 1]}`;
        }
    }

    tbody.innerHTML = '';

    if (MESES_VISIVEIS.length === 0) {
        tbody.innerHTML = `<tr><td colspan="3" style="text-align:center;padding:20px;color:#dc3545;">Nenhum mês dentro do intervalo selecionado. Ajuste as datas.</td></tr>`;
        return;
    }

    if (dadosFiltrados.length === 0) {
        tbody.innerHTML = `<tr><td colspan="${MESES_VISIVEIS.length + 3}" style="text-align:center;padding:20px;">Nenhum registro</td></tr>`;
        return;
    }

    const dtIni = document.getElementById('filtroDataInicio')?.value || '';
    const dtFim = document.getElementById('filtroDataFim')?.value || '';
    const periodoAtivo = !!(dtIni || dtFim);

    let contratosMensal = dadosFiltrados;
    if (periodoAtivo) {
        contratosMensal = dadosFiltrados.filter(d => contratoTemValorNoPeriodo(d, MESES_VISIVEIS));
    }

    if (contratosMensal.length === 0) {
        const msg = periodoAtivo
            ? 'Nenhum contrato possui valores no período selecionado.'
            : 'Nenhum registro';
        tbody.innerHTML = `<tr><td colspan="${MESES_VISIVEIS.length + 3}" style="text-align:center;padding:20px;">${msg}</td></tr>`;
        return;
    }

    contratosMensal.forEach(d => {
        const row = tbody.insertRow();
        const readonly = modoEdicao ? '' : 'readonly';
        const cC = row.insertCell(0);
        cC.className = 'contrato-cell';
        cC.innerHTML = `<strong>${d.contrato}</strong><small>${(d.contratada || '').substring(0, 22)}${(d.contratada || '').length > 22 ? '...' : ''}</small>`;
        row.insertCell(1).innerHTML = d.ul || '-';

        let total = 0;
        MESES_VISIVEIS.forEach(m => {
            const v = (d.mensal && d.mensal[m]) || 0;
            total += v;
            row.insertCell().innerHTML = `<input type="text" value="${formatarNumeroInput(v)}" ${readonly} onchange="atualizarMensal('${d.id}','${m}',this.value)" placeholder="0,00">`;
        });
        const cT = row.insertCell();
        cT.className = 'total-col';
        cT.innerHTML = formatarMoeda(total);
    });
}

/* ============================================================
   ATUALIZAÇÃO DE CAMPOS
   ============================================================ */
function atualizarCampo(id, campo, valor) {
    const item = dados.find(d => d.id === id);
    if (!item) return;
    const antigo = item[campo];
    item[campo] = valor;
    registrarHistorico(id, item.contrato, campo, antigo, valor);
    salvarItemFirebase(id);
}

function atualizarCampoNum(id, campo, valor) {
    const item = dados.find(d => d.id === id);
    if (!item) return;
    const antigo = item[campo];
    const novo = parseNumero(valor);
    item[campo] = novo;
    registrarHistorico(id, item.contrato, campo, antigo, novo);
    salvarItemFirebase(id);
    aplicarFiltros();
}

function atualizarCampoNumInt(id, campo, valor) {
    const item = dados.find(d => d.id === id);
    if (!item) return;
    const antigo = item[campo];
    const novo = parseInt(valor) || 0;
    item[campo] = novo;
    registrarHistorico(id, item.contrato, campo, antigo, novo);
    salvarItemFirebase(id);
}

function atualizarMensal(id, mes, valor) {
    const item = dados.find(d => d.id === id);
    if (!item) return;
    if (!item.mensal) item.mensal = {};
    const antigo = item.mensal[mes] || 0;
    const novo = parseNumero(valor);
    item.mensal[mes] = novo;
    registrarHistorico(id, item.contrato, `mensal.${mes}`, antigo, novo);

    const total = MESES_VISIVEIS.reduce((s, m) => s + ((item.mensal && item.mensal[m]) || 0), 0);
    document.querySelectorAll('#tabelaMensalBody tr').forEach(row => {
        if (row.cells[0] && row.cells[0].textContent.includes(item.contrato)) {
            row.cells[row.cells.length - 1].innerHTML = formatarMoeda(total);
        }
    });
    atualizarKPI();
    atualizarCardsUL();
    salvarItemFirebase(id);
}

function verDetalhes(id) {
    const item = dados.find(d => d.id === id); if (!item) return;
    const total = MESES_VISIVEIS.reduce((s, m) => s + ((item.mensal && item.mensal[m]) || 0), 0);
    const periodo = MESES_VISIVEIS.length > 0
        ? `${MESES_VISIVEIS[0]} a ${MESES_VISIVEIS[MESES_VISIVEIS.length - 1]}`
        : 'sem meses no intervalo';
    alert(`CONTRATO: ${item.contrato}\nUL: ${item.ul}\nBR: ${item.br}\nKM: ${item.km || '-'}\nServiço: ${item.servico}\nContratada: ${item.contratada}\nFiscal: ${item.fiscal || '-'}\nSituação: ${item.situacao || 'N/I'}\nVigência: ${item.vigencia || '-'}\nServiços: ${item.servicos || '-'}\nÚlt. Med. Lançada: ${item.ultimaMedLancada || '-'} (${item.mesUltimaMedLancada || '-'})\nÚlt. Med. Paga: ${item.ultimaMedPaga || '-'} (${item.mesUltimaMedPaga || '-'})\nValor Total: ${formatarMoeda(item.valorTotal || 0)}\nSaldo Empenho: ${formatarMoeda(item.saldoEmpenho)}\nTotal no período (${periodo}): ${formatarMoeda(total)}`);
}

/* ============================================================
   EVENTOS GLOBAIS
   ============================================================ */
document.addEventListener('keydown', function(e) {
    if (e.key === 'Escape') {
        fecharModal();
        fecharModalAdicionar();
        fecharModalAdicionarMes();
        fecharModalUpload();
        fecharModalHistorico();
    }
});
document.addEventListener('click', function(e) {
    if (e.target.classList.contains('modal-overlay')) {
        if (e.target.id === 'modalUpload') fecharModalUpload();
        else if (e.target.id === 'modalAdicionar') fecharModalAdicionar();
        else if (e.target.id === 'modalAdicionarMes') fecharModalAdicionarMes();
        else if (e.target.id === 'modalConfirm') fecharModal();
        else if (e.target.id === 'modalHistorico') fecharModalHistorico();
    }
});

/* ============================================================
   MEDIÇÕES SEI — SEM DUPLICIDADE
   ============================================================ */
function carregarMedicoesSEI() {
    database.ref(REF_MEDICOES).once('value').then(snapshot => {
        const val = snapshot.val();
        const lista = val ? Object.values(val) : [];

        /* ⭐ Deduplica por contrato + numMedicao — mantém o registro mais recente (maior timestamp do _id) */
        const mapa = new Map();
        lista.forEach(m => {
            const contrato = String(m.contrato || '').trim().replace(/\s+/g, '').toUpperCase();
            const num = String(m.numMedicao || '').trim();
            const chave = contrato + '||' + num;
            if (!chave || contrato === '||') return;
            const existente = mapa.get(chave);
            if (!existente) {
                mapa.set(chave, m);
            } else {
                // Mantém o que tem _id mais recente (timestamp embutido) — cai para o que tem procPagamento preenchido
                const tsAtual = (existente._id || '').split('_')[1] || '0';
                const tsNovo = (m._id || '').split('_')[1] || '0';
                if (Number(tsNovo) > Number(tsAtual) ||
                    (!existente.procPagamento && m.procPagamento)) {
                    mapa.set(chave, m);
                }
            }
        });

        medicoesSEI = Array.from(mapa.values());

        /* ⭐ Remove do Firebase os duplicados extras (os que não foram mantidos) */
        const idsMantidos = new Set(medicoesSEI.map(m => m._id || m.id));
        const updates = {};
        lista.forEach(m => {
            const id = m._id || m.id;
            if (id && !idsMantidos.has(id)) updates[`${REF_MEDICOES}/${id}`] = null;
        });
        if (Object.keys(updates).length > 0) {
            database.ref().update(updates)
                .then(() => console.log(`🧹 ${Object.keys(updates).length} medições duplicadas removidas do Firebase`))
                .catch(err => console.warn('Erro ao limpar duplicatas:', err));
        }

        popularFiltroContratoMedicoes();
        aplicarFiltrosMedicoes();
        mostrarStatus(`Medições carregadas (${medicoesSEI.length})`);
    }).catch(() => mostrarStatus('Erro ao carregar medições', 'erro'));
}

function salvarMedicoesSEI(silencioso) {
    if (!silencioso) mostrarStatus('Salvando medições...', 'info');
    database.ref(REF_MEDICOES).set(medicoesSEI).then(() => mostrarStatus('Medições salvas')).catch(err => mostrarStatus('Erro: ' + err.message, 'erro'));
}

function popularFiltroContratoMedicoes() {
    const sel = document.getElementById('filtroContratoMedicoes'); if (!sel) return;
    const chaves = [...new Set(medicoesSEI.map(m => String(m.contrato || '').trim().replace(/\s+/g, '').toUpperCase()).filter(Boolean))].sort();
    const atual = sel.value;
    sel.innerHTML = '<option value="todos">Todos os Contratos</option>' + chaves.map(c => `<option value="${c}">${c}</option>`).join('');
    if (chaves.includes(atual)) sel.value = atual;
}

function aplicarFiltrosMedicoes() {
    const ctr = (document.getElementById('filtroContratoMedicoes')?.value) || 'todos';
    const busca = (document.getElementById('buscaMedicoes')?.value || '').trim().toLowerCase();
    medicoesFiltradas = medicoesSEI.filter(m => {
        const chave = String(m.contrato || '').trim().replace(/\s+/g, '').toUpperCase();
        if (ctr !== 'todos' && chave !== ctr) return false;
        if (busca) {
            const alvo = [m.contrato, m.numMedicao, m.procPagamento, m.procSuporte].join(' ').toLowerCase();
            if (!alvo.includes(busca)) return false;
        }
        return true;
    });
    renderizarMedicoesSEI();
}

function renderizarMedicoesSEI() {
    const tbody = document.getElementById('tabelaMedicoesBody');
    const stats = document.getElementById('medicoesStats');
    if (!tbody) return;

    if (medicoesFiltradas.length === 0) {
        tbody.innerHTML = `<tr><td colspan="5" style="text-align:center;padding:20px;color:#64748b;">Nenhuma medição encontrada.</td></tr>`;
        if (stats) stats.innerHTML = '0 medições'; return;
    }

    /* ⭐ Agrupa por contrato normalizado (sem espaços/caixa) */
    const grupos = {};
    medicoesFiltradas.forEach(m => {
        const chave = String(m.contrato || '').trim().replace(/\s+/g, '').toUpperCase();
        if (!chave) return;
        if (!grupos[chave]) grupos[chave] = [];
        grupos[chave].push(m);
    });

    let html = '';
    Object.keys(grupos).sort().forEach(contrato => {
        /* ⭐ Ordena medições por numMedicao e depois por procPagamento */
        const itens = grupos[contrato].sort((a, b) => {
            const na = parseInt(a.numMedicao) || 0;
            const nb = parseInt(b.numMedicao) || 0;
            if (na !== nb) return na - nb;
            return String(a.procPagamento || '').localeCompare(String(b.procPagamento || ''));
        });

        const exp = contratosExpandidos.has(contrato);
        html += `<tr class="grupo-contrato" onclick="toggleGrupoContrato('${contrato}')">
            <td colspan="5" style="background:#1e293b;color:white;font-weight:600;cursor:pointer;padding:10px 12px;">
                <span style="margin-right:8px;">${exp ? '▼' : '▶'}</span> Contrato <strong>${contrato}</strong>
                <span style="float:right;font-weight:400;font-size:12px;opacity:0.8;">${itens.length} ${itens.length === 1 ? 'medição' : 'medições'}</span>
            </td></tr>`;
        if (exp) {
            itens.forEach(m => {
                const id = m._id || m.id || '';
                html += `<tr class="linha-medicao">
                    <td style="padding:6px 10px;text-align:center;font-weight:600;color:#4496CB;">${contrato}</td>
                    <td style="padding:6px 10px;text-align:center;font-weight:600;">${m.numMedicao || '-'}</td>
                    <td style="padding:6px 10px;"><div style="display:flex;align-items:center;gap:6px;justify-content:space-between;"><span style="font-family:monospace;font-size:12px;">${m.procPagamento || '-'}</span>${m.procPagamento ? `<button class="btn-copiar" onclick="event.stopPropagation();copiarProcesso('${m.procPagamento}')" title="Copiar processo">Copiar</button>` : ''}</div></td>
                    <td style="padding:6px 10px;"><div style="display:flex;align-items:center;gap:6px;justify-content:space-between;"><span style="font-family:monospace;font-size:12px;">${m.procSuporte || '-'}</span>${m.procSuporte ? `<button class="btn-copiar" onclick="event.stopPropagation();copiarProcesso('${m.procSuporte}')" title="Copiar processo">Copiar</button>` : ''}</div></td>
                    <td style="padding:6px 10px;text-align:center;"><button class="acao-btn acao-btn-view" onclick="event.stopPropagation();abrirModalEdicaoMedicao('${id}')" title="Editar">Editar</button></td>
                </tr>`;
            });
        }
    });
    tbody.innerHTML = html;
    if (stats) {
        const tot = Object.keys(grupos).length;
        stats.innerHTML = `<strong>${medicoesFiltradas.length}</strong> medições em <strong>${tot}</strong> contrato${tot > 1 ? 's' : ''}`;
    }
}
function copiarProcesso(numero) {
    if (!numero) return;
    if (navigator.clipboard && window.isSecureContext) {
        navigator.clipboard.writeText(numero).then(() => mostrarStatus('Copiado')).catch(() => fallbackCopiar(numero));
    } else fallbackCopiar(numero);
}
function fallbackCopiar(texto) {
    const ta = document.createElement('textarea');
    ta.value = texto; ta.style.position = 'fixed'; ta.style.left = '-9999px';
    document.body.appendChild(ta); ta.select();
    try { document.execCommand('copy'); mostrarStatus('Copiado'); } catch (e) { alert('Selecione manualmente: ' + texto); }
    document.body.removeChild(ta);
}

function toggleGrupoContrato(c) { if (contratosExpandidos.has(c)) contratosExpandidos.delete(c); else contratosExpandidos.add(c); renderizarMedicoesSEI(); }
function expandirTodosMedicoes() { medicoesFiltradas.forEach(m => { const k = String(m.contrato || '').trim().replace(/\s+/g, '').toUpperCase(); if (k) contratosExpandidos.add(k); }); renderizarMedicoesSEI(); }
function recolherTodosMedicoes() { contratosExpandidos.clear(); renderizarMedicoesSEI(); }

function excluirMedicao(id) {
    if (!id || !confirm('Excluir esta medição?')) return;
    const idx = medicoesSEI.findIndex(m => (m._id || m.id) === id);
    if (idx === -1) return;
    const rem = medicoesSEI.splice(idx, 1)[0];
    database.ref(`${REF_MEDICOES}/${id}`).remove().then(() => { popularFiltroContratoMedicoes(); aplicarFiltrosMedicoes(); mostrarStatus('Excluída'); })
        .catch(err => { medicoesSEI.push(rem); mostrarStatus('Erro: ' + err.message, 'erro'); });
}

function abrirModalMedicao() {
    idMedicaoEmEdicao = null;
    document.querySelector('#modalMedicao .modal-header h3').innerHTML = 'Adicionar Medição SEI';
    document.querySelector('#modalMedicao .modal-footer').innerHTML = `
        <button class="toolbar-btn" onclick="fecharModalMedicao()">Cancelar</button>
        <button class="toolbar-btn" onclick="confirmarAdicionarMedicao()" style="background:#2c7a30;color:white;">Adicionar</button>`;
    const sel = document.getElementById('addMedContrato'); if (!sel) return;
    sel.innerHTML = '<option value="">Selecione...</option>' + [...new Set(dados.map(d => d.contrato).filter(Boolean))].sort().map(c => `<option value="${c}">${c}</option>`).join('');
    document.getElementById('addMedNumero').value = '';
    document.getElementById('addMedProcPag').value = '';
    document.getElementById('addMedProcSup').value = '';
    document.getElementById('modalMedicao').classList.add('open');
}
function fecharModalMedicao() { document.getElementById('modalMedicao').classList.remove('open'); }

function confirmarAdicionarMedicao() {
    const ctr = document.getElementById('addMedContrato').value.trim();
    const num = document.getElementById('addMedNumero').value.trim();
    const pPag = document.getElementById('addMedProcPag').value.trim();
    const pSup = document.getElementById('addMedProcSup').value.trim();
    if (!ctr || !num) { alert('Preencha Contrato e Número'); return; }

    if (idMedicaoEmEdicao) {
        const med = medicoesSEI.find(m => (m._id || m.id) === idMedicaoEmEdicao);
        if (!med) return;
        Object.assign(med, { contrato: ctr, numMedicao: num, procPagamento: pPag, procSuporte: pSup });
        database.ref(`${REF_MEDICOES}/${idMedicaoEmEdicao}`).set(med).then(() => {
            fecharModalMedicao(); popularFiltroContratoMedicoes(); aplicarFiltrosMedicoes(); mostrarStatus('Medição atualizada');
        });
    } else {
        const nova = {
            _id: 'm_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6),
            contrato: ctr, numMedicao: num,
            procPagamento: pPag, procSuporte: pSup
        };
        medicoesSEI.push(nova);
        database.ref(`${REF_MEDICOES}/${nova._id}`).set(nova).then(() => {
            fecharModalMedicao(); popularFiltroContratoMedicoes(); aplicarFiltrosMedicoes(); mostrarStatus('Medição adicionada');
        });
    }
}

function abrirModalEdicaoMedicao(id) {
    const med = medicoesSEI.find(m => (m._id || m.id) === id);
    if (!med) return;
    idMedicaoEmEdicao = id;
    document.querySelector('#modalMedicao .modal-header h3').innerHTML = 'Editar Medição SEI';
    document.querySelector('#modalMedicao .modal-footer').innerHTML = `
        <button class="toolbar-btn" onclick="fecharModalMedicao()">Cancelar</button>
        <button class="toolbar-btn" onclick="excluirMedicao('${id}')" style="background:#dc3545;color:white;">Excluir</button>
        <button class="toolbar-btn" onclick="confirmarAdicionarMedicao()" style="background:#2c7a30;color:white;">Salvar</button>`;
    const sel = document.getElementById('addMedContrato');
    sel.innerHTML = '<option value="">Selecione...</option>' + [...new Set(dados.map(d => d.contrato).filter(Boolean))].sort().map(c => `<option value="${c}" ${c === med.contrato ? 'selected' : ''}>${c}</option>`).join('');
    document.getElementById('addMedNumero').value = med.numMedicao || '';
    document.getElementById('addMedProcPag').value = med.procPagamento || '';
    document.getElementById('addMedProcSup').value = med.procSuporte || '';
    document.getElementById('modalMedicao').classList.add('open');
}

function abrirModalUploadMedicoes() {
    document.getElementById('inputFileMedicoes').value = '';
    document.getElementById('infoUploadMedicoes').style.display = 'none';
    const btn = document.getElementById('btnProcessarMedicoes');
    btn.disabled = true; btn.style.background = '#94a3b8';
    document.getElementById('modalUploadMedicoes').classList.add('open');
}
function fecharModalUploadMedicoes() { document.getElementById('modalUploadMedicoes').classList.remove('open'); }

function handleFileMedicoes(event) {
    const file = event.target.files[0];
    if (!file) return;
    const info = document.getElementById('infoUploadMedicoes');
    info.style.display = 'block';
    info.innerHTML = `Lendo ${file.name}...`;

    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array', cellDates: true });
            let aba = workbook.Sheets[XLSX_CONFIG_MEDICOES.aba];
            if (!aba) {
                const similar = workbook.SheetNames.find(n => n.toLowerCase().includes('medi'));
                if (similar) aba = workbook.Sheets[similar];
                else { info.innerHTML = `Aba "${XLSX_CONFIG_MEDICOES.aba}" não encontrada.`; return; }
            }
            const matriz = XLSX.utils.sheet_to_json(aba, { header: 1, defval: '' });
            const extraidas = [];
            const chavesVistas = new Set();

            for (let i = XLSX_CONFIG_MEDICOES.linhaInicio - 1; i < matriz.length; i++) {
                const linha = matriz[i];
                if (!linha) continue;
                const contrato = String(linha[XLSX_CONFIG_MEDICOES.colContrato] || '').trim().replace(/\s+/g, '').toUpperCase();
                if (!contrato) continue;
                const num = String(linha[XLSX_CONFIG_MEDICOES.colNumMedicao] || '').trim();
                const chave = contrato + '||' + num;
                if (chavesVistas.has(chave)) continue; // ignora duplicatas dentro do próprio arquivo
                chavesVistas.add(chave);

                extraidas.push({
                    _id: 'm_' + Date.now() + '_' + i + '_' + Math.random().toString(36).slice(2, 5),
                    contrato,
                    numMedicao: num,
                    procPagamento: String(linha[XLSX_CONFIG_MEDICOES.colProcPagamento] || '').trim(),
                    procSuporte: String(linha[XLSX_CONFIG_MEDICOES.colProcSuporte] || '').trim()
                });
            }
            if (extraidas.length === 0) { info.innerHTML = `Nenhuma medição encontrada.`; return; }
            info.innerHTML = `<strong>${extraidas.length} medições</strong> encontradas em <strong>${file.name}</strong>.`;

            const btn = document.getElementById('btnProcessarMedicoes');
            btn.disabled = false; btn.style.background = '#2c7a30';
            btn.onclick = () => {
                const updates = {};
                let inseridas = 0, atualizadas = 0, removidas = 0;

                /* ⭐ 1) Deduplica o array local antes de fazer upsert */
                const mapaLocal = new Map();
                medicoesSEI.forEach(m => {
                    const c = String(m.contrato || '').trim().replace(/\s+/g, '').toUpperCase();
                    const n = String(m.numMedicao || '').trim();
                    const k = c + '||' + n;
                    if (!k || c === '') return;
                    if (!mapaLocal.has(k)) mapaLocal.set(k, m);
                    else {
                        // remove do Firebase o duplicado antigo
                        const idExtra = m._id || m.id;
                        if (idExtra) { updates[`${REF_MEDICOES}/${idExtra}`] = null; removidas++; }
                    }
                });
                medicoesSEI = Array.from(mapaLocal.values());

                /* ⭐ 2) Upsert das extraídas */
                extraidas.forEach(nova => {
                    const existente = medicoesSEI.find(m =>
                        String(m.contrato || '').trim().replace(/\s+/g, '').toUpperCase() === nova.contrato &&
                        String(m.numMedicao || '').trim() === nova.numMedicao
                    );
                    if (existente) {
                        existente.procPagamento = nova.procPagamento || existente.procPagamento || '';
                        existente.procSuporte = nova.procSuporte || existente.procSuporte || '';
                        updates[`${REF_MEDICOES}/${existente._id || existente.id}`] = existente;
                        atualizadas++;
                    } else {
                        medicoesSEI.push(nova);
                        updates[`${REF_MEDICOES}/${nova._id}`] = nova;
                        inseridas++;
                    }
                });

                database.ref().update(updates).then(() => {
                    fecharModalUploadMedicoes();
                    popularFiltroContratoMedicoes();
                    aplicarFiltrosMedicoes();
                    mostrarStatus(`✅ ${inseridas} novas, ${atualizadas} atualizadas, ${removidas} duplicatas removidas`);
                }).catch(err => mostrarStatus('Erro: ' + err.message, 'erro'));
            };
        } catch (err) {
            info.innerHTML = `Erro: ${err.message}`;
        }
    };
    reader.readAsArrayBuffer(file);
}

/* ============================================================
   NAVEGAÇÃO ENTRE SEÇÕES
   ============================================================ */
function irParaExecucao() {
    document.getElementById('secaoExecucao').style.display = 'block';
    if (document.getElementById('secaoCurvaS')) document.getElementById('secaoCurvaS').style.display = 'none';
    document.getElementById('secaoMedicoes').style.display = 'none';
    document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));
    document.querySelector('.nav-btn[data-secao="execucao"]').classList.add('active');
}
function irParaCurvaS() {
    if (!document.getElementById('secaoCurvaS')) return;
    document.getElementById('secaoExecucao').style.display = 'none';
    document.getElementById('secaoCurvaS').style.display = 'block';
    document.getElementById('secaoMedicoes').style.display = 'none';
    document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));
    document.querySelector('.nav-btn[data-secao="curvas"]').classList.add('active');
    if (typeof popularFiltrosCurvaS === 'function') popularFiltrosCurvaS();
    if (typeof renderizarCurvaS === 'function') renderizarCurvaS();
}
function irParaMedicoes() {
    document.getElementById('secaoExecucao').style.display = 'none';
    if (document.getElementById('secaoCurvaS')) document.getElementById('secaoCurvaS').style.display = 'none';
    document.getElementById('secaoMedicoes').style.display = 'block';
    document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));
    document.querySelector('.nav-btn[data-secao="medicoes"]').classList.add('active');
    if (medicoesSEI.length === 0) carregarMedicoesSEI();
}

/* ============================================================
   CURVA S — LARANJA NA ÚLTIMA MEDIÇÃO PAGA + IGNORA MESES ZERADOS
   ============================================================ */
function popularFiltrosCurvaS() {
    const selC = document.getElementById('filtroCurvaContrato');
    const selU = document.getElementById('filtroCurvaUL');
    if (!selC || !selU) return;
    const ctrs = [...new Set(dados.map(d => d.contrato).filter(Boolean))].sort();
    const uls = [...new Set(dados.map(d => d.ul).filter(Boolean))].sort();
    const cAt = selC.value, uAt = selU.value;
    selC.innerHTML = '<option value="todos">Todos os Contratos</option>' + ctrs.map(c => `<option value="${c}">${c}</option>`).join('');
    selU.innerHTML = '<option value="todas">Todas as ULs</option>' + uls.map(u => `<option value="${u}">${u}</option>`).join('');
    if (ctrs.includes(cAt)) selC.value = cAt;
    if (uls.includes(uAt)) selU.value = uAt;
}

function limparFiltrosCurvaS() {
    document.getElementById('filtroCurvaContrato').value = 'todos';
    document.getElementById('filtroCurvaUL').value = 'todas';
    document.getElementById('curvaDataInicio').value = '';
    document.getElementById('curvaDataFim').value = '';
    const ex = document.getElementById('curvaExibirMeta');
    if (ex) ex.value = 'sim';
    renderizarCurvaS();
}

function obterMesesCurvaS() {
    const dtIni = document.getElementById('curvaDataInicio')?.value || '';
    const dtFim = document.getElementById('curvaDataFim')?.value || '';
    if (!dtIni && !dtFim) return [...MESES];
    const mesIni = dtIni ? dtIni.slice(0, 7) : null;
    const mesFim = dtFim ? dtFim.slice(0, 7) : null;
    return MESES.filter(m => {
        if (mesIni && m < mesIni) return false;
        if (mesFim && m > mesFim) return false;
        return true;
    });
}

function primeiroMesAtivoContrato(d, meses) {
    for (let i = 0; i < meses.length; i++) {
        if (((d.mensal && d.mensal[meses[i]]) || 0) > 0) return i;
    }
    return -1;
}

const CORES_CONTRATOS = [
    '#0ea5e9', '#16a34a', '#e9a23b', '#7c3aed', '#dc3545',
    '#0891b2', '#d97706', '#ec4899', '#14b8a6', '#8b5cf6',
    '#f59e0b', '#ef4444', '#6366f1', '#84cc16', '#f97316'
];

function renderizarCurvaS() {
    if (!document.getElementById('secaoCurvaS')) return;
    const ctrSel = document.getElementById('filtroCurvaContrato')?.value || 'todos';
    const ulSel = document.getElementById('filtroCurvaUL')?.value || 'todas';
    const exibirMeta = (document.getElementById('curvaExibirMeta')?.value || 'sim') === 'sim';
    const mesesOriginais = obterMesesCurvaS();

    if (mesesOriginais.length === 0) {
        document.getElementById('kpiCurvaS').innerHTML = '<span>Nenhum mês no período selecionado.</span>';
        if (chartCurvaS) { chartCurvaS.destroy(); chartCurvaS = null; }
        document.getElementById('tabelaCurvaSBody').innerHTML = '<tr><td colspan="6" style="text-align:center;padding:20px;color:#dc3545;">Nenhum mês no período.</td></tr>';
        return;
    }

    const contratos = dados.filter(d => {
        if (ctrSel !== 'todos' && d.contrato !== ctrSel) return false;
        if (ulSel !== 'todas' && d.ul !== ulSel) return false;
        return true;
    });

    /* ---------- MODO 1: Contrato único ---------- */
    if (ctrSel !== 'todos' && contratos.length === 1) {
        const d = contratos[0];
        const idxInicio = primeiroMesAtivoContrato(d, mesesOriginais);
        const mesesBase = idxInicio >= 0 ? mesesOriginais.slice(idxInicio) : mesesOriginais;

        /* ⭐ Ignora meses com valor 0 (ainda não definidos) */
        const meses = mesesBase.filter(m => ((d.mensal && d.mensal[m]) || 0) > 0.0001);
        const mesesPlot = meses.length > 0 ? meses : mesesBase;

        const valoresMensais = mesesPlot.map(m => (d.mensal && d.mensal[m]) || 0);
        let acc = 0;
        const valoresAcumulados = valoresMensais.map(v => { acc += v; return acc; });

        const totalExecutado = acc;
        const valorTotal = d.valorTotal || 0;
        const saldoEmpenho = d.saldoEmpenho || 0;
        const pctExecTotal = valorTotal > 0 ? (totalExecutado / valorTotal) * 100 : 0;

        const mapMeses = { jan:0, fev:1, mar:2, abr:3, mai:4, jun:5, jul:6, ago:7, set:8, out:9, nov:10, dez:11 };
        let mesUltPagaISO = '';
        const mPagaStr = (d.mesUltimaMedPaga || '').trim().toLowerCase();
        if (mPagaStr) {
            const m = mPagaStr.match(/^([a-zç]{3})[\/\-\s]?(\d{2,4})$/);
            if (m) {
                let ano = parseInt(m[2], 10); if (ano < 100) ano += 2000;
                mesUltPagaISO = `${ano}-${String(mapMeses[m[1]] + 1).padStart(2, '0')}`;
            }
        }

        document.getElementById('kpiCurvaS').innerHTML = `
            <span>Contrato: <strong>${d.contrato}</strong></span>
            <span>Início Execução: <strong>${mesesPlot[0] || '-'}</strong></span>
            <span>Meses com Execução: <strong>${meses.length}</strong></span>
            <span>Executado: <strong>${formatarMoeda(totalExecutado)}</strong></span>
            <span>Valor Total: <strong>${formatarMoeda(valorTotal)}</strong></span>
            <span>Saldo Empenho: <strong>${formatarMoeda(saldoEmpenho)}</strong></span>
            <span>% Executado: <strong>${pctExecTotal.toFixed(1)}%</strong></span>
            <span style="background:rgba(245,158,11,0.25);border:1px solid #f59e0b;">Últ. Med. Paga: <strong>Nº ${d.ultimaMedPaga || '-'} (${d.mesUltimaMedPaga || '-'})</strong></span>
            <span>Últ. Med. Lançada: <strong>Nº ${d.ultimaMedLancada || '-'} (${d.mesUltimaMedLancada || '-'})</strong></span>
        `;
        const infoEl = document.getElementById('curvaInfo');
        if (infoEl) infoEl.textContent = `${mesesPlot.length} meses ativos (${mesesPlot[0]} a ${mesesPlot[mesesPlot.length - 1]})`;

        desenharGraficoSingle(mesesPlot, valoresMensais, valoresAcumulados, d, valorTotal, exibirMeta);
        renderizarTabelaCurvaS(mesesPlot, valoresMensais, valoresAcumulados, totalExecutado, valorTotal, mesUltPagaISO);
        return;
    }

    /* ---------- MODO 2: Todos / por UL ---------- */
    let idxInicioGlobal = -1;
    for (let i = 0; i < mesesOriginais.length; i++) {
        if (contratos.some(d => ((d.mensal && d.mensal[mesesOriginais[i]]) || 0) > 0)) {
            idxInicioGlobal = i; break;
        }
    }
    const mesesBase = idxInicioGlobal >= 0 ? mesesOriginais.slice(idxInicioGlobal) : mesesOriginais;
    const valoresMensaisBase = mesesBase.map(m => contratos.reduce((s, d) => s + ((d.mensal && d.mensal[m]) || 0), 0));
    /* ⭐ Ignora meses com somatório zero */
    const meses = mesesBase.filter((_, i) => Math.abs(valoresMensaisBase[i]) > 0.0001);
    const mesesPlot = meses.length > 0 ? meses : mesesBase;

    const valoresMensaisGeral = mesesPlot.map(m => contratos.reduce((s, d) => s + ((d.mensal && d.mensal[m]) || 0), 0));
    let accGeral = 0;
    const valoresAcumuladosGeral = valoresMensaisGeral.map(v => { accGeral += v; return accGeral; });

    const totalExecutado = accGeral;
    const valorTotalGeral = contratos.reduce((s, d) => s + (d.valorTotal || 0), 0);
    const saldoEmpenhoGeral = contratos.reduce((s, d) => s + (d.saldoEmpenho || 0), 0);
    const pctExecTotal = valorTotalGeral > 0 ? (totalExecutado / valorTotalGeral) * 100 : 0;

    const mapMeses = { jan:0, fev:1, mar:2, abr:3, mai:4, jun:5, jul:6, ago:7, set:8, out:9, nov:10, dez:11 };
    let mesMaisRecenteLan = null, ultLanNum = 0, ultLanMes = '';
    let mesMaisRecentePaga = null, ultPagaNum = 0, ultPagaMes = '';
    contratos.forEach(d => {
        const mesStr = (d.mesUltimaMedLancada || '').trim().toLowerCase();
        if (mesStr) {
            const m = mesStr.match(/^([a-zç]{3})[\/\-\s]?(\d{2,4})$/);
            if (m) {
                let ano = parseInt(m[2], 10); if (ano < 100) ano += 2000;
                const iso = `${ano}-${String(mapMeses[m[1]] + 1).padStart(2, '0')}`;
                if (!mesMaisRecenteLan || iso > mesMaisRecenteLan) {
                    mesMaisRecenteLan = iso;
                    ultLanNum = d.ultimaMedLancada || 0;
                    ultLanMes = iso;
                }
            }
        }
        const mesP = (d.mesUltimaMedPaga || '').trim().toLowerCase();
        if (mesP) {
            const m = mesP.match(/^([a-zç]{3})[\/\-\s]?(\d{2,4})$/);
            if (m) {
                let ano = parseInt(m[2], 10); if (ano < 100) ano += 2000;
                const iso = `${ano}-${String(mapMeses[m[1]] + 1).padStart(2, '0')}`;
                if (!mesMaisRecentePaga || iso > mesMaisRecentePaga) {
                    mesMaisRecentePaga = iso;
                    ultPagaNum = d.ultimaMedPaga || 0;
                    ultPagaMes = iso;
                }
            }
        }
    });
    const fmtMesAno = iso => {
        if (!iso) return '-';
        const [a, mm] = iso.split('-');
        return `${NOMES_MES[parseInt(mm, 10) - 1]}/${a.slice(2)}`;
    };

    document.getElementById('kpiCurvaS').innerHTML = `
        <span>Contratos: <strong>${contratos.length}</strong></span>
        <span>1ª Execução: <strong>${mesesPlot[0] || '-'}</strong></span>
        <span>Meses com Execução: <strong>${meses.length}</strong></span>
        <span>Executado: <strong>${formatarMoeda(totalExecutado)}</strong></span>
        <span>Valor Total: <strong>${formatarMoeda(valorTotalGeral)}</strong></span>
        <span>Saldo Empenho: <strong>${formatarMoeda(saldoEmpenhoGeral)}</strong></span>
        <span>% Executado: <strong>${pctExecTotal.toFixed(1)}%</strong></span>
        <span style="background:rgba(245,158,11,0.25);border:1px solid #f59e0b;">Últ. Med. Paga: <strong>Nº ${ultPagaNum || '-'} (${fmtMesAno(ultPagaMes)})</strong></span>
        <span>Últ. Med. Lançada: <strong>Nº ${ultLanNum || '-'} (${fmtMesAno(ultLanMes)})</strong></span>
    `;
    const infoEl = document.getElementById('curvaInfo');
    if (infoEl) infoEl.textContent = `${mesesPlot.length} meses ativos (${mesesPlot[0]} a ${mesesPlot[mesesPlot.length - 1]})`;

    const datasetsIndividuais = [];
    let corIdx = 0;
    contratos.forEach(d => {
        const idxLocal = primeiroMesAtivoContrato(d, mesesPlot);
        if (idxLocal === -1) return;

        const dadosLinha = mesesPlot.map((m, i) => {
            if (i < idxLocal) return null;
            return (d.mensal && d.mensal[m]) || 0;
        });

        let acc = 0;
        const acum = dadosLinha.map(v => {
            if (v === null) return null;
            acc += v;
            return acc;
        });

        const cor = CORES_CONTRATOS[corIdx % CORES_CONTRATOS.length];
        corIdx++;

        datasetsIndividuais.push({
            label: `${d.contrato} (acum.)`,
            data: acum,
            type: 'line',
            borderColor: cor,
            backgroundColor: 'transparent',
            borderWidth: 1.8,
            borderDash: [4, 3],
            pointRadius: 2,
            pointHoverRadius: 4,
            tension: 0.3,
            spanGaps: false,
            fill: false,
            yAxisID: 'y'
        });
    });

    desenharGraficoMulti(mesesPlot, valoresMensaisGeral, valoresAcumuladosGeral, datasetsIndividuais, valorTotalGeral, exibirMeta, contratos);
    renderizarTabelaCurvaS(mesesPlot, valoresMensaisGeral, valoresAcumuladosGeral, totalExecutado, valorTotalGeral, mesMaisRecentePaga);
}

function desenharGraficoSingle(meses, valoresMensais, valoresAcumulados, contratoObj, valorTotal, exibirMeta) {
    const canvas = document.getElementById('graficoCurvaS');
    if (!canvas || typeof Chart === 'undefined') return;
    const ctx = canvas.getContext('2d');
    if (chartCurvaS) chartCurvaS.destroy();

    const labels = meses.map(m => { const [a, mm] = m.split('-'); return `${mm}/${a.slice(2)}`; });

    const mapMeses = { jan:0, fev:1, mar:2, abr:3, mai:4, jun:5, jul:6, ago:7, set:8, out:9, nov:10, dez:11 };
    let idxUltPaga = -1;
    const mesUltPaga = (contratoObj.mesUltimaMedPaga || '').trim().toLowerCase();
    if (mesUltPaga) {
        const mP = mesUltPaga.match(/^([a-zç]{3})[\/\-\s]?(\d{2,4})$/);
        if (mP) {
            let anoP = parseInt(mP[2], 10); if (anoP < 100) anoP += 2000;
            const iso = `${anoP}-${String(mapMeses[mP[1]] + 1).padStart(2, '0')}`;
            idxUltPaga = meses.indexOf(iso);
        }
    }
    const idxIni = primeiroMesAtivoContrato(contratoObj, meses);

    const dadosUltPaga = meses.map((_, i) => {
        if (idxUltPaga === -1) return null;
        if (idxIni !== -1 && i < idxIni) return null;
        if (i > idxUltPaga) return null;
        return valoresAcumulados[i];
    });

    const datasets = [
        {
            label: `Execução Mensal — ${contratoObj.contrato} (R$)`,
            data: valoresMensais,
            backgroundColor: 'rgba(68, 150, 203, 0.55)',
            borderColor: '#4496CB',
            borderWidth: 1,
            borderRadius: 6,
            yAxisID: 'y',
            order: 5
        },
        {
            label: `Acumulado — ${contratoObj.contrato} (R$)`,
            data: valoresAcumulados,
            type: 'line',
            borderColor: '#16a34a',
            backgroundColor: 'rgba(22, 163, 74, 0.12)',
            borderWidth: 3,
            pointBackgroundColor: '#16a34a',
            pointBorderColor: '#fff',
            pointBorderWidth: 2,
            pointRadius: 4,
            pointHoverRadius: 6,
            tension: 0.35,
            fill: true,
            yAxisID: 'y',
            order: 4
        },
        {
            label: `Última Medição Paga — Nº ${contratoObj.ultimaMedPaga || '-'} (${contratoObj.mesUltimaMedPaga || '-'})`,
            data: dadosUltPaga,
            type: 'line',
            borderColor: '#f59e0b',
            backgroundColor: 'rgba(245, 158, 11, 0.15)',
            borderWidth: 4,
            pointBackgroundColor: '#f59e0b',
            pointBorderColor: '#fff',
            pointBorderWidth: 2,
            pointRadius: 5,
            pointHoverRadius: 8,
            tension: 0.35,
            spanGaps: false,
            fill: true,
            yAxisID: 'y',
            order: 3
        }
    ];

    if (exibirMeta && valorTotal > 0) {
        datasets.push({
            label: `Meta — Valor Total (${formatarMoedaCurta(valorTotal)})`,
            data: meses.map(() => valorTotal),
            type: 'line',
            borderColor: '#dc3545',
            backgroundColor: 'transparent',
            borderWidth: 2.2,
            borderDash: [8, 5],
            pointRadius: 0,
            pointHoverRadius: 0,
            tension: 0,
            fill: false,
            yAxisID: 'y',
            order: 2
        });
    }

    chartCurvaS = new Chart(ctx, {
        type: 'bar',
        data: { labels, datasets },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            interaction: { mode: 'index', intersect: false },
            plugins: {
                legend: { position: 'top', labels: { font: { size: 12, weight: '600' }, usePointStyle: true, padding: 16 } },
                tooltip: {
                    callbacks: {
                        label: ctx => {
                            if (ctx.parsed.y === null) return null;
                            if (ctx.dataset.label.startsWith('Última Medição Paga')) {
                                return ` ${ctx.dataset.label}: ${formatarMoeda(ctx.parsed.y)}`;
                            }
                            return ` ${ctx.dataset.label}: ${formatarMoeda(ctx.parsed.y)}`;
                        }
                    }
                }
            },
            scales: {
                y: { beginAtZero: true, ticks: { callback: v => formatarMoedaCurta(v), font: { size: 11 } }, grid: { color: 'rgba(148, 163, 184, 0.15)' } },
                x: { ticks: { font: { size: 11 }, maxRotation: 45, minRotation: 0 }, grid: { display: false } }
            }
        }
    });
}

function desenharGraficoMulti(meses, valoresMensaisGeral, valoresAcumuladosGeral, datasetsIndividuais, valorTotalGeral, exibirMeta, contratosFiltrados) {
    const canvas = document.getElementById('graficoCurvaS');
    if (!canvas || typeof Chart === 'undefined') return;
    const ctx = canvas.getContext('2d');
    if (chartCurvaS) chartCurvaS.destroy();

    const labels = meses.map(m => { const [a, mm] = m.split('-'); return `${mm}/${a.slice(2)}`; });

    let mesMaisRecentePaga = null;
    const mapMeses = { jan:0, fev:1, mar:2, abr:3, mai:4, jun:5, jul:6, ago:7, set:8, out:9, nov:10, dez:11 };
    (contratosFiltrados || []).forEach(d => {
        const mP = (d.mesUltimaMedPaga || '').trim().toLowerCase();
        if (!mP) return;
        const m = mP.match(/^([a-zç]{3})[\/\-\s]?(\d{2,4})$/);
        if (!m) return;
        let ano = parseInt(m[2], 10); if (ano < 100) ano += 2000;
        const iso = `${ano}-${String(mapMeses[m[1]] + 1).padStart(2, '0')}`;
        if (!mesMaisRecentePaga || iso > mesMaisRecentePaga) mesMaisRecentePaga = iso;
    });

    const idxUltPaga = mesMaisRecentePaga ? meses.indexOf(mesMaisRecentePaga) : -1;
    let idxIniGlobal = -1;
    for (let i = 0; i < meses.length; i++) {
        if (valoresMensaisGeral[i] > 0.0001) { idxIniGlobal = i; break; }
    }
    if (idxIniGlobal === -1) idxIniGlobal = 0;

    const dadosUltPaga = meses.map((_, i) => {
        if (idxUltPaga === -1) return null;
        if (i < idxIniGlobal) return null;
        if (i > idxUltPaga) return null;
        return valoresAcumuladosGeral[i];
    });

    const datasets = [
        {
            label: 'Execução Mensal Geral (R$)',
            data: valoresMensaisGeral,
            backgroundColor: 'rgba(68, 150, 203, 0.45)',
            borderColor: '#4496CB',
            borderWidth: 1,
            borderRadius: 6,
            yAxisID: 'y',
            order: 6
        },
        {
            label: 'Curva S Geral — Acumulado (R$)',
            data: valoresAcumuladosGeral,
            type: 'line',
            borderColor: '#16a34a',
            backgroundColor: 'rgba(22, 163, 74, 0.10)',
            borderWidth: 3,
            pointBackgroundColor: '#16a34a',
            pointBorderColor: '#fff',
            pointBorderWidth: 2,
            pointRadius: 4,
            pointHoverRadius: 6,
            tension: 0.35,
            fill: true,
            yAxisID: 'y',
            order: 5
        },
        {
            label: `Última Medição Paga (mais recente)`,
            data: dadosUltPaga,
            type: 'line',
            borderColor: '#f59e0b',
            backgroundColor: 'rgba(245, 158, 11, 0.15)',
            borderWidth: 4,
            pointBackgroundColor: '#f59e0b',
            pointBorderColor: '#fff',
            pointBorderWidth: 2,
            pointRadius: 5,
            pointHoverRadius: 8,
            tension: 0.35,
            spanGaps: false,
            fill: true,
            yAxisID: 'y',
            order: 4
        },
        ...datasetsIndividuais.map(ds => ({ ...ds, order: 3 }))
    ];

    if (exibirMeta && valorTotalGeral > 0) {
        datasets.push({
            label: `Meta Geral — Valor Total (${formatarMoedaCurta(valorTotalGeral)})`,
            data: meses.map(() => valorTotalGeral),
            type: 'line',
            borderColor: '#dc3545',
            backgroundColor: 'transparent',
            borderWidth: 2.4,
            borderDash: [8, 5],
            pointRadius: 0,
            pointHoverRadius: 0,
            tension: 0,
            fill: false,
            yAxisID: 'y',
            order: 2
        });
    }

    chartCurvaS = new Chart(ctx, {
        type: 'bar',
        data: { labels, datasets },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            interaction: { mode: 'index', intersect: false },
            plugins: {
                legend: {
                    position: 'top',
                    labels: { font: { size: 11, weight: '600' }, usePointStyle: true, padding: 12, boxWidth: 10 }
                },
                tooltip: {
                    callbacks: {
                        label: ctx => {
                            if (ctx.parsed.y === null) return null;
                            if (ctx.dataset.label.startsWith('Última Medição Paga')) {
                                return ` ${ctx.dataset.label}: ${formatarMoeda(ctx.parsed.y)}`;
                            }
                            return ` ${ctx.dataset.label}: ${formatarMoeda(ctx.parsed.y)}`;
                        }
                    }
                }
            },
            scales: {
                y: { beginAtZero: true, ticks: { callback: v => formatarMoedaCurta(v), font: { size: 11 } }, grid: { color: 'rgba(148, 163, 184, 0.15)' } },
                x: { ticks: { font: { size: 11 }, maxRotation: 45, minRotation: 0 }, grid: { display: false } }
            }
        }
    });
}

function renderizarTabelaCurvaS(meses, valoresMensais, valoresAcumulados, totalExecutado, valorTotalGeral, mesUltPaga) {
    const tbody = document.getElementById('tabelaCurvaSBody');
    if (!tbody) return;
    let html = '';
    meses.forEach((m, idx) => {
        const vMensal = valoresMensais[idx];
        const accTabela = valoresAcumulados[idx];
        const pct = valorTotalGeral > 0 ? (accTabela / valorTotalGeral) * 100 : 0;
        const saldoRestante = Math.max(valorTotalGeral - accTabela, 0);
        const [ano, mm] = m.split('-');
        const nomeMes = NOMES_MES[parseInt(mm, 10) - 1] || mm;
        const isUltPaga = mesUltPaga && m === mesUltPaga;
        const rowStyle = isUltPaga ? 'background:#fff7ed;border-left:3px solid #f59e0b;' : '';
        const badge = isUltPaga
            ? ' <span style="display:inline-block;background:#f59e0b;color:#fff;font-size:0.65rem;font-weight:700;padding:2px 6px;border-radius:999px;margin-left:6px;">Últ. Med. Paga</span>'
            : '';
        html += `<tr>
            <td style="${rowStyle}font-weight:600;text-align:left;padding-left:12px;">${nomeMes}/${ano}${badge}</td>
            <td>${formatarMoeda(vMensal)}</td>
            <td style="font-weight:600;color:#2c7a30;">${formatarMoeda(accTabela)}</td>
            <td>${pct.toFixed(1)}%</td>
            <td><div class="progress-bar-wrapper"><div class="progress-bar-fill" style="width:${Math.min(pct, 100)}%;"></div></div></td>
            <td style="color:#64748b;">${formatarMoeda(saldoRestante)}</td>
        </tr>`;
    });
    tbody.innerHTML = html;
}

function exportarCurvaSCSV() {
    const ctrSel = document.getElementById('filtroCurvaContrato')?.value || 'todos';
    const ulSel = document.getElementById('filtroCurvaUL')?.value || 'todas';
    const mesesOriginais = obterMesesCurvaS();
    const contratos = dados.filter(d => {
        if (ctrSel !== 'todos' && d.contrato !== ctrSel) return false;
        if (ulSel !== 'todas' && d.ul !== ulSel) return false;
        return true;
    });
    let meses = mesesOriginais;
    if (ctrSel !== 'todos' && contratos.length === 1) {
        const idx = primeiroMesAtivoContrato(contratos[0], mesesOriginais);
        if (idx >= 0) meses = mesesOriginais.slice(idx);
    } else {
        let idxG = -1;
        for (let i = 0; i < mesesOriginais.length; i++) {
            if (contratos.some(d => ((d.mensal && d.mensal[mesesOriginais[i]]) || 0) > 0)) { idxG = i; break; }
        }
        if (idxG >= 0) meses = mesesOriginais.slice(idxG);
    }
    const valorTotalGeral = contratos.reduce((s, d) => s + (d.valorTotal || 0), 0);
    const linhas = ['Mês;Valor Mensal;Acumulado;% Executado;Saldo Restante'];
    let acc = 0;
    meses.forEach(m => {
        const v = contratos.reduce((s, d) => s + ((d.mensal && d.mensal[m]) || 0), 0);
        acc += v;
        const pct = valorTotalGeral > 0 ? (acc / valorTotalGeral) * 100 : 0;
        const saldo = Math.max(valorTotalGeral - acc, 0);
        linhas.push(`${m};${v.toFixed(2).replace('.', ',')};${acc.toFixed(2).replace('.', ',')};${pct.toFixed(1)}%;${saldo.toFixed(2).replace('.', ',')}`);
    });
    const blob = new Blob(['\ufeff' + linhas.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `curva_s_${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    mostrarStatus('CSV exportado!');
}

/* ============================================================
   HISTÓRICO
   ============================================================ */
function abrirModalHistorico(contratoFiltro) {
    document.getElementById('modalHistorico').classList.add('open');
    const sel = document.getElementById('filtroHistoricoContrato');
    if (sel) {
        const ctrs = [...new Set(historicoAlteracoes.map(h => h.contrato).filter(Boolean))].sort();
        const atual = contratoFiltro || 'todos';
        sel.innerHTML = '<option value="todos">Todos os Contratos</option>' + ctrs.map(c => `<option value="${c}" ${c === atual ? 'selected' : ''}>${c}</option>`).join('');
        if (atual === 'todos') sel.value = 'todos';
    }
    if (!historicoCarregado) carregarHistorico();
    else aplicarFiltrosHistorico();
}
function fecharModalHistorico() { document.getElementById('modalHistorico').classList.remove('open'); }

function carregarHistorico() {
    const tbody = document.getElementById('tabelaHistoricoBody');
    tbody.innerHTML = '<tr><td colspan="6" class="historico-vazio">Carregando...</td></tr>';
    database.ref(REF_HISTORICO).once('value').then(snapshot => {
        const val = snapshot.val();
        historicoAlteracoes = val ? Object.values(val).sort((a, b) => new Date(b.dataHora) - new Date(a.dataHora)) : [];
        historicoCarregado = true;
        aplicarFiltrosHistorico();
    }).catch(err => {
        tbody.innerHTML = `<tr><td colspan="6" class="historico-vazio">Erro: ${err.message}</td></tr>`;
    });
}

function aplicarFiltrosHistorico() {
    const ctr = document.getElementById('filtroHistoricoContrato')?.value || 'todos';
    const campo = document.getElementById('filtroHistoricoCampo')?.value || 'todos';
    const busca = (document.getElementById('buscaHistorico')?.value || '').toLowerCase().trim();
    historicoFiltrado = historicoAlteracoes.filter(h => {
        if (ctr !== 'todos' && h.contrato !== ctr) return false;
        if (campo !== 'todos' && h.campo !== campo) return false;
        if (busca) {
            const alvo = [h.contrato, h.campo, h.valorAntigo, h.valorNovo, h.usuario].join(' ').toLowerCase();
            if (!alvo.includes(busca)) return false;
        }
        return true;
    });
    renderizarHistorico();
}

function renderizarHistorico() {
    const tbody = document.getElementById('tabelaHistoricoBody');
    const stats = document.getElementById('historicoStats');
    if (stats) stats.textContent = `${historicoFiltrado.length} registro${historicoFiltrado.length !== 1 ? 's' : ''}`;
    if (historicoFiltrado.length === 0) {
        tbody.innerHTML = '<tr><td colspan="6" class="historico-vazio">Nenhum registro encontrado.</td></tr>';
        return;
    }
    tbody.innerHTML = historicoFiltrado.map(h => {
        const data = new Date(h.dataHora);
        const dataStr = data.toLocaleDateString('pt-BR') + ' ' + data.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
        return `<tr>
            <td>${dataStr}</td>
            <td><strong>${h.contrato || '-'}</strong></td>
            <td>${h.campo || '-'}</td>
            <td>${h.valorAntigo || '-'}</td>
            <td>${h.valorNovo || '-'}</td>
            <td>${h.usuario || '-'}</td>
        </tr>`;
    }).join('');
}

function limparFiltrosHistorico() {
    document.getElementById('filtroHistoricoContrato').value = 'todos';
    document.getElementById('filtroHistoricoCampo').value = 'todos';
    document.getElementById('buscaHistorico').value = '';
    aplicarFiltrosHistorico();
}

/* ============================================================
   ORDENAÇÃO DA TABELA DE CONTRATOS
   ============================================================ */
function parseContratoNumero(c) {
    if (!c) return { num: 0, ano: 0 };
    const m = String(c).match(/^(\d+)\s*\/\s*(\d{2,4})$/);
    if (!m) return { num: 0, ano: 0 };
    let ano = parseInt(m[2], 10);
    if (ano < 100) ano += 2000;
    return { num: parseInt(m[1], 10), ano };
}

function parseBRNumero(br) {
    if (!br) return 0;
    const m = String(br).match(/\d+/);
    return m ? parseInt(m[0], 10) : 0;
}

function parseDataBRTimestamp(str) {
    if (!str) return 0;
    const m = String(str).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (!m) return 0;
    const d = new Date(parseInt(m[3], 10), parseInt(m[2], 10) - 1, parseInt(m[1], 10));
    return isNaN(d.getTime()) ? 0 : d.getTime();
}

function parseMesAnoBRTimestamp(str) {
    if (!str) return 0;
    const s = String(str).trim().toLowerCase();
    const mapMeses = {
        jan: 0, fev: 1, mar: 2, abr: 3, mai: 4, jun: 5,
        jul: 6, ago: 7, set: 8, out: 9, nov: 10, dez: 11
    };
    const m = s.match(/^([a-zç]{3})[\/\-\s]?(\d{2,4})$/);
    if (!m) return 0;
    const mes = mapMeses[m[1].substring(0, 3)];
    if (mes === undefined) return 0;
    let ano = parseInt(m[2], 10);
    if (ano < 100) ano += 2000;
    const d = new Date(ano, mes, 1);
    return isNaN(d.getTime()) ? 0 : d.getTime();
}

function ordemSituacao(s) {
    if (!s) return 99;
    const l = String(s).toLowerCase();
    if (l.includes('ativo')) return 1;
    if (l.includes('aguardando')) return 2;
    if (l.includes('conclu')) return 3;
    if (l.includes('cancel')) return 4;
    return 50;
}

function compararPorCampo(a, b, campo) {
    switch (campo) {
        case 'contrato': {
            const ca = parseContratoNumero(a.contrato);
            const cb = parseContratoNumero(b.contrato);
            if (ca.ano !== cb.ano) return ca.ano - cb.ano;
            return ca.num - cb.num;
        }
        case 'br': {
            const ba = parseBRNumero(a.br);
            const bb = parseBRNumero(b.br);
            if (ba !== bb) return ba - bb;
            return String(a.br || '').localeCompare(String(b.br || ''), 'pt-BR', { numeric: true });
        }
        case 'situacao':
            return ordemSituacao(a.situacao) - ordemSituacao(b.situacao);
        case 'vigencia':
        case 'servicos': {
            const ta = parseDataBRTimestamp(a[campo]);
            const tb = parseDataBRTimestamp(b[campo]);
            if (ta === 0 && tb !== 0) return 1;
            if (tb === 0 && ta !== 0) return -1;
            return ta - tb;
        }
        case 'mesUltimaMedLancada':
        case 'mesUltimaMedPaga': {
            const ta = parseMesAnoBRTimestamp(a[campo]);
            const tb = parseMesAnoBRTimestamp(b[campo]);
            if (ta === 0 && tb !== 0) return 1;
            if (tb === 0 && ta !== 0) return -1;
            return ta - tb;
        }
        case 'ultimaMedLancada':
        case 'ultimaMedPaga':
        case 'saldoEmpenho':
        case 'valorTotal': {
            const na = Number(a[campo]) || 0;
            const nb = Number(b[campo]) || 0;
            return na - nb;
        }
        default: {
            const sa = String(a[campo] || '');
            const sb = String(b[campo] || '');
            if (!sa && sb) return 1;
            if (!sb && sa) return -1;
            return sa.localeCompare(sb, 'pt-BR', { numeric: true, sensitivity: 'base' });
        }
    }
}

function ordenarContratos(campo) {
    if (!campo) return;

    if (ordenacaoContratos.campo === campo) {
        ordenacaoContratos.direcao = ordenacaoContratos.direcao === 'asc' ? 'desc' : 'asc';
    } else {
        ordenacaoContratos.campo = campo;
        ordenacaoContratos.direcao = 'asc';
    }

    const dir = ordenacaoContratos.direcao === 'asc' ? 1 : -1;
    dadosFiltrados.sort((a, b) => compararPorCampo(a, b, campo) * dir);

    atualizarIndicadoresOrdenacao();
    renderizarTabelaContratos();
    mostrarStatus(`Ordenado por ${campo} (${ordenacaoContratos.direcao === 'asc' ? 'ASC' : 'DESC'})`, 'info');
}

function atualizarIndicadoresOrdenacao() {
    document.querySelectorAll('.th-sortable').forEach(th => {
        const ind = th.querySelector('.sort-ind');
        if (!ind) return;
        const campo = th.getAttribute('data-campo');
        if (ordenacaoContratos.campo === campo) {
            ind.textContent = ordenacaoContratos.direcao === 'asc' ? ' ▲' : ' ▼';
        } else {
            ind.textContent = '';
        }
    });
}
