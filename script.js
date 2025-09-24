const form = document.getElementById('admissaoForm');
const nomeInput = document.querySelector('input[id=nome_usuario]');
const sobrenomeInput = document.querySelector('input[id=sobrenome_usuario]');
const rgInput = document.querySelector('input[id=rg_usuario]');
const cpfInput = document.querySelector('input[id=cpf_usuario]');
const empresa_selector = document.querySelector('select[id=empresa_usuario]');
const estado_selector = document.querySelector('select[id=loja]');
const dataInput = document.querySelector('input[id=admissao_usuario]');
const matriculaInput = document.querySelector('input[id=matricula_usuario]');
const msg = document.getElementById('msg');
const bt_doc = document.getElementById('baixardocBtn');
const bt_concluir = document.getElementById('concluirBtn');

function aplicarRestricaoTecla(classe, regex) {
    document.querySelectorAll(classe).forEach(campo => {
        campo.addEventListener('keypress', (e) => {
            const char = String.fromCharCode(e.which || e.keyCode);
            if (regex.test(char)) {
                e.preventDefault();
            }
        });
    });
}

aplicarRestricaoTecla('.somente-letras', /[^A-Za-zÀ-ÖØ-öø-ÿ\s]/);

aplicarRestricaoTecla('.somente-numeros', /[^0-9]/);

document.querySelectorAll('.somente-letras').forEach(campo => {
    campo.addEventListener('input', () => {
        campo.value = campo.value
            .toLowerCase()
            .split(' ')
            .map(p => p.charAt(0).toUpperCase() + p.slice(1))
            .join(' ');
    });
});

function gerarMatricula() {
    const now = new Date();
    const pad = n => String(n).padStart(2, '0');
    const ts = now.getFullYear() + pad(now.getMonth() + 1) + pad(now.getDate()) + pad(now.getHours()) + pad(now.getMinutes()) + pad(now.getSeconds());
    const rnd = Math.floor(Math.random() * 900 + 100);
    return `${ts}-${rnd}`;
}

form.addEventListener('submit', (ev) => {
    ev.preventDefault();

    const nome = nomeInput.value;
    const sobrenome = sobrenomeInput.value;
    const RG = rgInput.value;
    const CPF = cpfInput.value;
    const empresa = empresa_selector.options[empresa_selector.selectedIndex]?.text || '';
    const estado = estado_selector.options[estado_selector.selectedIndex]?.text || '';
    const dataOrigin = dataInput.value;
    const [ano, mes, dia] = dataOrigin.split('-');
    const data = `${dia}/${mes}/${ano}`;

    if (!nome || !sobrenome || !RG || !CPF || !empresa || !estado || !data) {
        msg.style.display = '';
        msg.textContent = 'Preencha todos os campos antes de concluir.';
        return;
    }

    const matricula = gerarMatricula();
    matriculaInput.value = matricula;

    nomeInput.disabled = true;
    sobrenomeInput.disabled = true;
    rgInput.disabled = true;
    cpfInput.disabled = true;
    dataInput.disabled = true;

    empresa_selector.disabled = true;
    estado_selector.disabled = true;

    document.getElementById('concluirBtn').style.display = "none"

    msg.style.display = '';
    msg.innerHTML = `Concluído. Matrícula gerada: <strong>${matricula}</strong>. Os campos agora são somente leitura.`;

    bt_doc.addEventListener('click', () => {
        baixarDoc(nome, sobrenome, RG, CPF, empresa, estado, data, matricula);
        bt_doc.style.background = "#d1d1d14d";
        bt_doc.style.color = "#00000024"
        bt_doc.style.cursor = "not-allowed";
    }, { once: true });
    bt_doc.style.display = ''
});

document.getElementById('limparBtn').addEventListener('click', () => {
    if (!confirm('Limpar o formulário?')) return;
    bt_doc.style.display = 'none'
    nomeInput.value = '';
    sobrenomeInput.value = '';
    rgInput.value = '';
    cpfInput.value = '';
    empresa_selector.selectedIndex = 0;
    estado_selector.selectedIndex = 0;
    dataInput.value = '';
    matriculaInput.value = '';

    nomeInput.disabled = false;
    sobrenomeInput.disabled = false;
    rgInput.disabled = false;
    cpfInput.disabled = false;
    dataInput.disabled = false;
    empresa_selector.disabled = false;
    estado_selector.disabled = false;
    bt_concluir.style.display = '';
    bt_doc.style.cursor = '';
    bt_doc.style.background = '';
    bt_doc.style.color = '';
    msg.style.display = 'none';

    console.log('Formulário limpo');
});