import { LightningElement, api, wire } from 'lwc';
import { ShowToastEvent } from 'lightning/platformShowToastEvent';
import LightningConfirm from 'lightning/confirm';
import criarUploadSession from '@salesforce/apex/SharePointUploadController.criarUploadSession';
import registrarDocumento from '@salesforce/apex/SharePointUploadController.registrarDocumento';
import listarDocumentos from '@salesforce/apex/SharePointUploadController.listarDocumentos';
import obterUrlPreview from '@salesforce/apex/SharePointUploadController.obterUrlPreview';
import excluirDocumento from '@salesforce/apex/SharePointUploadController.excluirDocumento';
import extensoesAceitas from '@salesforce/apex/SharePointUploadController.extensoesAceitas';
import obterDadosEmailNfe from '@salesforce/apex/SharePointUploadController.obterDadosEmailNfe';
import enviarEmailNfe from '@salesforce/apex/SharePointUploadController.enviarEmailNfe';
import temPermissaoExcluir from '@salesforce/customPermission/Excluir_Documento_SharePoint';
import { criarZip } from './zipUtil';

// O ZIP é montado em memória no browser. Acima disso o navegador tende a
// travar ou estourar a aba, então melhor avisar do que falhar no meio.
const LIMITE_ZIP_BYTES = 500 * 1024 * 1024;

// Múltiplo exato de 320 KiB, como o Graph exige para chunks intermediários.
const CHUNK = 5 * 1024 * 1024;

// Tipo MIME de cada extensão aceita.
//
// O accept precisa dos dois formatos. No desktop a extensão basta, mas os
// seletores de arquivo do iOS e do Android decidem quais origens oferecer
// (câmera, galeria, arquivos) a partir do tipo MIME: só com extensão o iOS
// tende a abrir apenas "Procurar" e a não deixar marcar vários itens.
//
// Extensão sem MIME aqui continua funcionando — entra no accept só como
// extensão, que é o comportamento anterior.
const MIME_POR_EXTENSAO = {
    pdf: 'application/pdf',
    png: 'image/png',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    gif: 'image/gif',
    webp: 'image/webp',
    heic: 'image/heic',
    mp4: 'video/mp4',
    mov: 'video/quicktime',
    doc: 'application/msword',
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xls: 'application/vnd.ms-excel',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    ppt: 'application/vnd.ms-powerpoint',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    txt: 'text/plain',
    csv: 'text/csv',
    zip: 'application/zip'
};

export default class SharePointUploader extends LightningElement {
    @api recordId;
    @api objectApiName;

    documentos = [];
    carregando = true;
    erroLista;

    // Estado da fila de upload
    enviando = false;
    progresso = 0;       // do arquivo atual
    nomeAtual;
    indiceAtual = 0;
    totalArquivos = 0;

    // Extensões aceitas, vindas de SharePoint_Config__mdt. Lista vazia = sem
    // restrição; o Apex aplica a mesma regra e é ele quem de fato barra.
    extensoes = [];

    @wire(extensoesAceitas)
    receberExtensoes({ data }) {
        if (data) {
            this.extensoes = data;
        }
    }

    /**
     * accept do file input: extensões e tipos MIME. undefined quando não há
     * restrição configurada.
     *
     * Isto é só para o seletor de arquivos. Quem de fato barra é permitido(),
     * que compara pela extensão, e o Apex, que repete a checagem — incluir o
     * MIME aqui não afrouxa a regra.
     */
    get accept() {
        if (this.extensoes.length === 0) {
            return undefined;
        }
        const partes = [];
        this.extensoes.forEach((e) => {
            partes.push(`.${e}`);
            const mime = MIME_POR_EXTENSAO[e];
            if (mime && !partes.includes(mime)) {
                partes.push(mime);
            }
        });
        return partes.join(',');
    }

    get textoExtensoes() {
        return this.extensoes.map((e) => `.${e}`).join(', ');
    }

    get temRestricaoDeTipo() {
        return this.extensoes.length > 0;
    }

    /** Mesma regra do Apex: última extensão, minúscula, sem ponto. */
    extensaoDe(nome) {
        const ponto = nome.lastIndexOf('.');
        if (ponto < 0 || ponto === nome.length - 1) {
            return '';
        }
        return nome.substring(ponto + 1).trim().toLowerCase();
    }

    permitido(nome) {
        return (
            this.extensoes.length === 0 ||
            this.extensoes.includes(this.extensaoDe(nome))
        );
    }

    // Estado do modal de pré-visualização
    previewAberto = false;
    previewUrl;
    previewNome;
    previewCarregando = false;

    connectedCallback() {
        this.carregarDocumentos();
    }

    // ----------------------------- Listagem -----------------------------

    async carregarDocumentos() {
        this.carregando = true;
        this.erroLista = undefined;
        try {
            this.documentos = await listarDocumentos({ recordId: this.recordId });
        } catch (e) {
            this.documentos = [];
            this.erroLista = e?.body?.message || e?.message || 'Erro ao listar documentos.';
        } finally {
            this.carregando = false;
        }
    }

    handleAtualizar() {
        this.carregarDocumentos();
    }

    get temDocumentos() {
        return !this.carregando && this.documentos.length > 0;
    }

    get vazio() {
        return !this.carregando && !this.erroLista && this.documentos.length === 0;
    }

    get contador() {
        const n = this.documentos.length;
        return n === 1 ? '1 arquivo' : `${n} arquivos`;
    }

    /**
     * Só controla a exibição do botão. O gate de verdade é o
     * FeatureManagement.checkPermission no Apex — o método é invocável
     * direto do console do navegador, esconder o botão não protege nada.
     */
    get podeExcluir() {
        return temPermissaoExcluir === true;
    }

    /** "Enviando 2 de 5 — nota.pdf" ou "Enviando nota.pdf" quando é um só. */
    get rotuloEnvio() {
        if (!this.nomeAtual) {
            return 'Enviando…';
        }
        return this.totalArquivos > 1
            ? `Enviando ${this.indiceAtual} de ${this.totalArquivos} — ${this.nomeAtual}`
            : `Enviando ${this.nomeAtual}`;
    }

    // ------------------------------ Upload ------------------------------

    async handleFile(event) {
        const input = event.target;
        const selecionados = Array.from(input.files || []);
        if (selecionados.length === 0) {
            return;
        }

        // O accept do input só filtra o diálogo; arrastar e soltar passa por
        // cima dele. Recusar aqui evita subir chunks para o Apex negar depois.
        const arquivos = selecionados.filter((f) => this.permitido(f.name));
        const recusados = selecionados.filter((f) => !this.permitido(f.name));

        if (recusados.length > 0) {
            this.notificarTipoInvalido(recusados);
        }
        if (arquivos.length === 0) {
            input.value = null;
            return;
        }

        this.enviando = true;
        this.totalArquivos = arquivos.length;
        this.indiceAtual = 0;

        const falhas = [];
        let enviados = 0;

        // Fila sequencial de propósito: cada arquivo já sobe em chunks, e
        // disparar tudo em paralelo convida 429 de throttling do Graph.
        // Uma falha não aborta os arquivos seguintes.
        for (const file of arquivos) {
            this.indiceAtual += 1;
            this.nomeAtual = file.name;
            this.progresso = 0;

            try {
                await this.enviarUm(file);
                enviados += 1;
            } catch (e) {
                falhas.push({
                    nome: file.name,
                    erro: e?.body?.message || e?.message || 'Erro desconhecido.'
                });
            }
        }

        // Uma única recarga no fim, não uma por arquivo.
        await this.carregarDocumentos();
        this.notificarResultado(enviados, falhas);

        this.enviando = false;
        this.nomeAtual = undefined;
        this.totalArquivos = 0;
        this.indiceAtual = 0;
        // Permite reenviar os mesmos arquivos sem trocar de registro.
        input.value = null;
    }

    /** Sobe um arquivo e grava o registro correspondente. */
    async enviarUm(file) {
        const uploadUrl = await criarUploadSession({
            recordId: this.recordId,
            fileName: file.name,
            fileSize: file.size
        });

        const item = await this.enviarChunks(uploadUrl, file);
        if (!item) {
            throw new Error(
                'Upload terminou sem o driveItem final. Arquivo pode estar incompleto no SharePoint.'
            );
        }

        // Mantém o Documento_Sharepoint__c alimentado: a lista acima vem da
        // pasta, mas o registro preserva a opção de relatório e automação.
        await registrarDocumento({
            recordId: this.recordId,
            fileName: file.name,
            webUrl: item.webUrl,
            graphItemId: item.id,
            tamanhoKb: Math.round(file.size / 1024)
        });
    }

    notificarTipoInvalido(recusados) {
        const nomes = recusados.slice(0, 3).map((f) => f.name).join(', ');
        const resto = recusados.length > 3 ? ` e mais ${recusados.length - 3}` : '';
        this.dispatchEvent(
            new ShowToastEvent({
                title:
                    recusados.length === 1
                        ? 'Tipo de arquivo não permitido'
                        : 'Tipos de arquivo não permitidos',
                message: `${nomes}${resto}. Tipos aceitos: ${this.textoExtensoes}.`,
                variant: 'error',
                mode: 'sticky'
            })
        );
    }

    notificarResultado(enviados, falhas) {
        if (falhas.length === 0) {
            this.dispatchEvent(
                new ShowToastEvent({
                    title: enviados === 1 ? 'Documento enviado' : 'Documentos enviados',
                    message:
                        enviados === 1
                            ? 'Arquivo salvo no SharePoint.'
                            : `${enviados} arquivos salvos no SharePoint.`,
                    variant: 'success'
                })
            );
            return;
        }

        // Nomeia até 3 falhas; além disso só o total, para o toast não estourar.
        const nomes = falhas.slice(0, 3).map((f) => f.nome).join(', ');
        const resto = falhas.length > 3 ? ` e mais ${falhas.length - 3}` : '';
        const detalhe = falhas.length === 1 ? ` — ${falhas[0].erro}` : '';

        this.dispatchEvent(
            new ShowToastEvent({
                title: enviados > 0 ? 'Envio parcial' : 'Falha no envio',
                message:
                    (enviados > 0 ? `${enviados} enviado(s). ` : '') +
                    `Falhou: ${nomes}${resto}.${detalhe}`,
                variant: enviados > 0 ? 'warning' : 'error',
                mode: 'sticky'
            })
        );
    }

    /** Envia o arquivo em chunks. O último chunk devolve o driveItem criado. */
    async enviarChunks(uploadUrl, file) {
        let item = null;

        for (let inicio = 0; inicio < file.size; inicio += CHUNK) {
            const fim = Math.min(inicio + CHUNK, file.size);

            // Sem Authorization: a uploadUrl já vem pré-autorizada pelo Graph.
            const resp = await fetch(uploadUrl, {
                method: 'PUT',
                headers: {
                    'Content-Range': `bytes ${inicio}-${fim - 1}/${file.size}`
                },
                body: file.slice(inicio, fim)
            });

            if (!resp.ok) {
                throw new Error(`Chunk ${inicio}-${fim - 1} falhou: HTTP ${resp.status}`);
            }

            this.progresso = Math.round((fim / file.size) * 100);

            // 202 = chunk aceito, continue. 200/201 = arquivo completo.
            if (resp.status === 200 || resp.status === 201) {
                item = await resp.json();
            }
        }

        return item;
    }

    // ------------------------- Baixar tudo (ZIP) -------------------------

    zipando = false;
    zipRotulo;

    get zipDesabilitado() {
        return this.zipando || this.enviando || this.carregando;
    }

    /**
     * Baixa todos os arquivos da pasta e entrega um único .zip.
     *
     * O binário não passa pelo Apex: relista a pasta (as downloadUrl expiram
     * em cerca de uma hora e a lista na tela pode estar velha), baixa cada
     * arquivo direto do SharePoint e monta o ZIP no browser.
     */
    async handleBaixarZip() {
        this.zipando = true;
        this.zipRotulo = 'Preparando…';
        try {
            const docs = await listarDocumentos({ recordId: this.recordId });
            if (docs.length === 0) {
                this.toast('Nada para baixar', 'A pasta não tem arquivos.', 'info');
                return;
            }

            const total = docs.reduce((s, d) => s + (d.tamanhoBytes || 0), 0);
            if (total > LIMITE_ZIP_BYTES) {
                this.toast(
                    'Arquivos grandes demais para um ZIP',
                    `Total de ${Math.round(total / 1024 / 1024)} MB; o limite é ` +
                        `${LIMITE_ZIP_BYTES / 1024 / 1024} MB. Baixe os arquivos individualmente.`,
                    'warning',
                    'sticky'
                );
                return;
            }

            const arquivos = [];
            const falhas = [];
            for (let i = 0; i < docs.length; i++) {
                const d = docs[i];
                this.zipRotulo = `Baixando ${i + 1} de ${docs.length} — ${d.nome}`;
                try {
                    const resp = await fetch(d.downloadUrl);
                    if (!resp.ok) {
                        throw new Error(`HTTP ${resp.status}`);
                    }
                    arquivos.push({
                        nome: d.nome,
                        dados: new Uint8Array(await resp.arrayBuffer())
                    });
                } catch (e) {
                    falhas.push(d.nome);
                }
            }

            if (arquivos.length === 0) {
                this.toast('Falha ao baixar', 'Nenhum arquivo pôde ser baixado.', 'error', 'sticky');
                return;
            }

            this.zipRotulo = 'Compactando…';
            this.baixarBlob(criarZip(arquivos), this.nomeDoZip());

            if (falhas.length > 0) {
                this.toast(
                    'ZIP gerado com falhas',
                    `${arquivos.length} arquivo(s) incluídos. Não baixou: ${falhas.join(', ')}.`,
                    'warning',
                    'sticky'
                );
            }
        } catch (e) {
            this.toast(
                'Falha ao gerar o ZIP',
                e?.body?.message || e?.message || 'Erro desconhecido.',
                'error',
                'sticky'
            );
        } finally {
            this.zipando = false;
            this.zipRotulo = undefined;
        }
    }

    nomeDoZip() {
        const d = new Date();
        const p = (n) => String(n).padStart(2, '0');
        return `anexos-${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}.zip`;
    }

    baixarBlob(blob, nome) {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = nome;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        // Revoga depois: revogar na hora cancela o download em alguns navegadores.
        setTimeout(() => URL.revokeObjectURL(url), 60000);
    }

    toast(title, message, variant, mode) {
        this.dispatchEvent(new ShowToastEvent({ title, message, variant, mode }));
    }

    // ------------------------- E-mail NF-e / CC-e -------------------------

    emailAberto = false;
    emailCarregando = false;
    emailEnviando = false;
    emailErro;
    emailAnexos = [];     // { id, nome, tipo, tamanhoBytes, downloadUrl, marcado }
    emailPara = '';
    emailCc = '';
    emailAssunto = '';
    emailCorpo = '';

    /** O botão só faz sentido no Pedido: é onde a NF-e é anexada. */
    get mostrarEmailNfe() {
        return this.objectApiName === 'Pedido__c';
    }

    get emailSemAnexos() {
        return !this.emailCarregando && this.emailAnexos.length === 0;
    }

    get emailEnviarDesabilitado() {
        return (
            this.emailCarregando ||
            this.emailEnviando ||
            this.emailAnexos.filter((a) => a.marcado).length === 0
        );
    }

    get emailRotuloEnviar() {
        return this.emailEnviando ? 'Enviando…' : 'Enviar e-mail';
    }

    async handleAbrirEmail() {
        this.emailAberto = true;
        this.emailCarregando = true;
        this.emailErro = undefined;
        this.emailAnexos = [];
        try {
            const d = await obterDadosEmailNfe({ recordId: this.recordId });
            this.emailPara = d.para || '';
            this.emailCc = '';
            this.emailAssunto = d.assunto || '';
            this.emailCorpo = d.corpo || '';
            this.emailAnexos = (d.anexos || []).map((a) => ({
                ...a,
                marcado: true,
                rotulo: `${a.nome} (${a.tipo}, ${this.formatarBytes(a.tamanhoBytes)})`
            }));
        } catch (e) {
            this.emailErro = e?.body?.message || e?.message || 'Erro ao preparar o e-mail.';
        } finally {
            this.emailCarregando = false;
        }
    }

    formatarBytes(b) {
        if (!b || b < 1024) {
            return `${b || 0} B`;
        }
        return b < 1024 * 1024 ? `${Math.round(b / 1024)} KB` : `${(b / 1024 / 1024).toFixed(1)} MB`;
    }

    handleEmailCampo(event) {
        const campo = event.target.dataset.campo;
        this[campo] = event.target.value;
    }

    handleEmailAnexo(event) {
        const id = event.target.dataset.id;
        this.emailAnexos = this.emailAnexos.map((a) =>
            a.id === id ? { ...a, marcado: event.target.checked } : a
        );
    }

    handleFecharEmail() {
        if (!this.emailEnviando) {
            this.emailAberto = false;
        }
    }

    /** ArrayBuffer -> base64 em blocos: btoa de uma string gigante estoura a pilha. */
    paraBase64(buffer) {
        const bytes = new Uint8Array(buffer);
        let bin = '';
        for (let i = 0; i < bytes.length; i += 0x8000) {
            bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
        }
        return btoa(bin);
    }

    async handleEnviarEmail() {
        this.emailEnviando = true;
        this.emailErro = undefined;
        try {
            // Os bytes vêm do próprio SharePoint (downloadUrl pré-autorizada);
            // o Apex confere nome e tamanho contra a pasta antes de anexar.
            const anexos = [];
            for (const a of this.emailAnexos.filter((x) => x.marcado)) {
                const resp = await fetch(a.downloadUrl);
                if (!resp.ok) {
                    throw new Error(`Não foi possível baixar ${a.nome} (HTTP ${resp.status}).`);
                }
                anexos.push({ nome: a.nome, base64: this.paraBase64(await resp.arrayBuffer()) });
            }

            await enviarEmailNfe({
                recordId: this.recordId,
                para: this.emailPara,
                cc: this.emailCc,
                assunto: this.emailAssunto,
                corpo: this.emailCorpo,
                anexos
            });

            this.emailAberto = false;
            this.toast(
                'E-mail enviado',
                `${anexos.length} anexo(s) enviados para ${this.emailPara}.`,
                'success'
            );
        } catch (e) {
            // Mantém o modal aberto com o que o usuário digitou.
            this.emailErro = e?.body?.message || e?.message || 'Erro desconhecido ao enviar.';
        } finally {
            this.emailEnviando = false;
        }
    }

    // ------------------------- Pré-visualização -------------------------

    async handlePreview(event) {
        const itemId = event.currentTarget.dataset.id;
        const doc = this.documentos.find((d) => d.id === itemId);

        this.previewNome = doc?.nome;
        this.previewUrl = undefined;
        this.previewCarregando = true;
        this.previewAberto = true;

        try {
            this.previewUrl = await obterUrlPreview({ itemId });
        } catch (e) {
            this.previewAberto = false;
            this.dispatchEvent(
                new ShowToastEvent({
                    title: 'Falha na pré-visualização',
                    message: e?.body?.message || e?.message || 'Erro desconhecido.',
                    variant: 'error'
                })
            );
        } finally {
            this.previewCarregando = false;
        }
    }

    handleFecharPreview() {
        this.previewAberto = false;
        this.previewUrl = undefined;
        this.previewNome = undefined;
    }

    // ------------------------------ Exclusão ------------------------------

    async handleExcluir(event) {
        const itemId = event.currentTarget.dataset.id;
        const doc = this.documentos.find((d) => d.id === itemId);
        if (!doc) {
            return;
        }

        const confirmado = await LightningConfirm.open({
            label: 'Excluir documento',
            message:
                `Excluir "${doc.nome}" do SharePoint?\n\n` +
                'O arquivo vai para a lixeira do site e pode ser recuperado por 93 dias.',
            variant: 'header',
            theme: 'warning'
        });
        if (!confirmado) {
            return;
        }

        this.carregando = true;
        try {
            await excluirDocumento({ recordId: this.recordId, itemId });
            this.dispatchEvent(
                new ShowToastEvent({
                    title: 'Documento excluído',
                    message: `${doc.nome} foi para a lixeira do SharePoint.`,
                    variant: 'success'
                })
            );
        } catch (e) {
            this.dispatchEvent(
                new ShowToastEvent({
                    title: 'Falha ao excluir',
                    message: e?.body?.message || e?.message || 'Erro desconhecido.',
                    variant: 'error',
                    mode: 'sticky'
                })
            );
        } finally {
            // Recarrega em qualquer caso: se falhou, mostra o estado real da pasta.
            await this.carregarDocumentos();
        }
    }
}