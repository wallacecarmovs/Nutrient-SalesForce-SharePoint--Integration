/**
 * Gerador de ZIP minimo, sem dependencias, so no browser.
 *
 * Usa o metodo STORE (sem compressao): os anexos sao PDF, imagem, XML e
 * planilha, que ja sao comprimidos ou ganham pouco, e assim nao precisamos de
 * biblioteca de terceiros (Static Resource) nem de CompressionStream.
 *
 * O binario nunca passa pelo Apex: o browser baixa cada arquivo pela
 * downloadUrl pre-autorizada e monta o ZIP localmente.
 */

let tabelaCrc;

function tabela() {
    if (!tabelaCrc) {
        tabelaCrc = new Uint32Array(256);
        for (let n = 0; n < 256; n++) {
            let c = n;
            for (let k = 0; k < 8; k++) {
                c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
            }
            tabelaCrc[n] = c >>> 0;
        }
    }
    return tabelaCrc;
}

export function crc32(bytes) {
    const t = tabela();
    let c = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
        c = t[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
}

function dataHoraDos(d) {
    const hora = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    const ano = Math.max(d.getFullYear(), 1980);
    const data = ((ano - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    return { hora, data };
}

/** Garante nomes unicos dentro do ZIP: "a.pdf", "a (1).pdf", ... */
function nomeUnico(nome, usados) {
    if (!usados.has(nome.toLowerCase())) {
        usados.add(nome.toLowerCase());
        return nome;
    }
    const ponto = nome.lastIndexOf('.');
    const base = ponto > 0 ? nome.substring(0, ponto) : nome;
    const ext = ponto > 0 ? nome.substring(ponto) : '';
    let i = 1;
    let candidato = `${base} (${i})${ext}`;
    while (usados.has(candidato.toLowerCase())) {
        i += 1;
        candidato = `${base} (${i})${ext}`;
    }
    usados.add(candidato.toLowerCase());
    return candidato;
}

/**
 * @param {Array<{nome: string, dados: Uint8Array}>} arquivos
 * @returns {Blob} application/zip
 */
export function criarZip(arquivos) {
    const enc = new TextEncoder();
    const agora = dataHoraDos(new Date());
    const usados = new Set();
    const partes = [];
    const central = [];
    let deslocamento = 0;

    arquivos.forEach((arq) => {
        const nome = enc.encode(nomeUnico(arq.nome, usados));
        const dados = arq.dados;
        const crc = crc32(dados);

        // Local file header (30 bytes + nome). Bit 11 = nome em UTF-8.
        const lh = new DataView(new ArrayBuffer(30));
        lh.setUint32(0, 0x04034b50, true);
        lh.setUint16(4, 20, true);
        lh.setUint16(6, 0x0800, true);
        lh.setUint16(8, 0, true); // STORE
        lh.setUint16(10, agora.hora, true);
        lh.setUint16(12, agora.data, true);
        lh.setUint32(14, crc, true);
        lh.setUint32(18, dados.length, true);
        lh.setUint32(22, dados.length, true);
        lh.setUint16(26, nome.length, true);
        lh.setUint16(28, 0, true);
        partes.push(lh.buffer, nome, dados);

        // Central directory header (46 bytes + nome).
        const ch = new DataView(new ArrayBuffer(46));
        ch.setUint32(0, 0x02014b50, true);
        ch.setUint16(4, 20, true);
        ch.setUint16(6, 20, true);
        ch.setUint16(8, 0x0800, true);
        ch.setUint16(10, 0, true);
        ch.setUint16(12, agora.hora, true);
        ch.setUint16(14, agora.data, true);
        ch.setUint32(16, crc, true);
        ch.setUint32(20, dados.length, true);
        ch.setUint32(24, dados.length, true);
        ch.setUint16(28, nome.length, true);
        ch.setUint32(42, deslocamento, true);
        central.push(ch.buffer, nome);

        deslocamento += 30 + nome.length + dados.length;
    });

    const tamanhoCentral = central.reduce((s, p) => s + (p.byteLength ?? p.length), 0);

    const fim = new DataView(new ArrayBuffer(22));
    fim.setUint32(0, 0x06054b50, true);
    fim.setUint16(8, arquivos.length, true);
    fim.setUint16(10, arquivos.length, true);
    fim.setUint32(12, tamanhoCentral, true);
    fim.setUint32(16, deslocamento, true);

    return new Blob([...partes, ...central, fim.buffer], { type: 'application/zip' });
}
