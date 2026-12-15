/**
 * Ponte entre o LWC de upload e o Microsoft Graph.
 *
 * O Apex nunca carrega o binário: ele só cria a upload session e devolve a
 * uploadUrl pré-autorizada, que o browser consome direto. Isso evita o limite
 * de heap do Apex e mantém o arquivo fora do File Storage do Salesforce.
 */
public with sharing class SharePointUploadController {

    /**
     * Erros de negócio da integração.
     *
     * AuraHandledException é lançada só na borda @AuraEnabled: dentro do miolo
     * ela quebraria qualquer execução fora de contexto Aura/VF com
     * "System.LimitException: Can only throw this exception type from
     * VisualForce or Aura context" — que é incatchável e apaga a causa real.
     */
    public class SharePointException extends Exception {}

    private static final String EXPAND_THUMBS =
        '$expand=thumbnails&$orderby=lastModifiedDateTime%20desc';

    @TestVisible
    private static SharePoint_Config__mdt configCache;

    private static SharePoint_Config__mdt cfg() {
        if (configCache == null) {
            configCache = SharePoint_Config__mdt.getInstance('Default');
            if (configCache == null) {
                throw new SharePointException(
                    'Registro "Default" de SharePoint_Config__mdt não encontrado.');
            }
        }
        return configCache;
    }

    /**
     * Garante o caminho da pasta do registro e cria a upload session.
     * Retorna a uploadUrl para o LWC enviar os chunks direto ao SharePoint.
     */
    @AuraEnabled
    public static String criarUploadSession(Id recordId, String fileName, Integer fileSize) {
        try {
            return criarUploadSessionImpl(recordId, fileName, fileSize);
        } catch (SharePointException e) {
            throw new AuraHandledException(e.getMessage());
        }
    }

    /** Implementação sem AuraHandledException — chamável de testes e de Execute Anonymous. */
    public static String criarUploadSessionImpl(Id recordId, String fileName, Integer fileSize) {
        if (recordId == null || String.isBlank(fileName)) {
            throw new SharePointException('recordId e fileName são obrigatórios.');
        }

        // Barreira real. O LWC também filtra pelo accept e avisa antes de subir,
        // mas aquilo é conveniência: criarUploadSession é invocável direto do
        // console do navegador, e é aqui que a extensão precisa ser recusada.
        validarExtensao(fileName);

        String caminho = pastaDoRegistro(recordId) + '/' + sanitizar(fileName);

        HttpRequest req = new HttpRequest();
        req.setEndpoint('callout:Graph_SharePoint/v1.0/drives/' + cfg().Drive_Id__c
            + '/root:/' + encodeCaminho(caminho)
            + ':/createUploadSession');
        req.setMethod('POST');
        req.setHeader('Content-Type', 'application/json');
        // Só conflictBehavior. Incluir 'fileSize' aqui devolve
        // 400 invalidRequest — não é aceito por este endpoint.
        req.setBody(JSON.serialize(new Map<String, Object>{
            'item' => new Map<String, Object>{
                '@microsoft.graph.conflictBehavior' => 'rename'
            }
        }));

        HttpResponse res = new Http().send(req);
        if (res.getStatusCode() != 200) {
            throw new SharePointException('Erro ao criar sessão de upload (HTTP '
                + res.getStatusCode() + '): ' + res.getBody());
        }

        Map<String, Object> body =
            (Map<String, Object>) JSON.deserializeUntyped(res.getBody());
        return (String) body.get('uploadUrl');
    }

    /** Grava o link após o LWC concluir o upload. */
    @AuraEnabled
    public static Id registrarDocumento(Id recordId, String fileName, String webUrl,
                                        String graphItemId, Integer tamanhoKb) {
        try {
            return registrarDocumentoImpl(recordId, fileName, webUrl, graphItemId, tamanhoKb);
        } catch (SharePointException e) {
            throw new AuraHandledException(e.getMessage());
        }
    }

    /** Implementação sem AuraHandledException — chamável de testes e de Execute Anonymous. */
    public static Id registrarDocumentoImpl(Id recordId, String fileName, String webUrl,
                                            String graphItemId, Integer tamanhoKb) {
        if (recordId == null) {
            throw new SharePointException('recordId é obrigatório.');
        }

        // Name é AutoNumber (DS-{000000}) e não pode ser atribuído por Apex —
        // o nome do arquivo vai em Nome_Arquivo__c.
        Documento_Sharepoint__c doc = new Documento_Sharepoint__c(
            Nome_Arquivo__c  = String.isBlank(fileName) ? null : fileName.abbreviate(255),
            Graph_Item_Id__c = graphItemId,
            Tamanho_KB__c    = tamanhoKb
        );

        // URL__c é Text(255). Link truncado é pior que link ausente: o registro
        // continua recuperável pelo Graph_Item_Id__c.
        if (String.isNotBlank(webUrl) && webUrl.length() <= 255) {
            doc.URL__c = webUrl;
        }

        // Lookup resolvido pelo mapeamento, não por if/else: incluir um objeto
        // novo é criar um registro de SharePoint_Pasta__mdt, sem tocar no Apex.
        doc.put(mapeamentoDe(recordId).Campo_Lookup__c, recordId);

        insert doc;
        return doc.Id;
    }

    // ======================= Listagem e pre-visualizacao =======================

    /**
     * Um arquivo da pasta do registro, como o LWC precisa dele.
     *
     * O `webUrl` do SharePoint e deliberadamente omitido: entregue ao browser,
     * ele revela o caminho da biblioteca e convida o usuario a editar a URL e
     * navegar pelas outras pastas. O `downloadUrl` e pre-autorizado e aponta
     * para um unico arquivo, sem expor a estrutura.
     */
    public class DocumentoDTO {
        @AuraEnabled public String id;
        @AuraEnabled public String nome;
        @AuraEnabled public String tamanho;        // formatado para exibicao
        @AuraEnabled public Long   tamanhoBytes;
        @AuraEnabled public String modificadoEm;   // ISO-8601
        @AuraEnabled public String downloadUrl;
        @AuraEnabled public String thumbnailUrl;
        @AuraEnabled public String mimeType;
        @AuraEnabled public Boolean previsualizavel;
        @AuraEnabled public String icone;          // nome do icone SLDS
    }

    /**
     * Lista o conteudo real da pasta do registro no SharePoint.
     *
     * A pasta e a fonte da verdade: arquivo subido direto pelo SharePoint
     * aparece aqui, e arquivo apagado la some daqui. Sem sincronizacao.
     */
    @AuraEnabled
    public static List<DocumentoDTO> listarDocumentos(Id recordId) {
        try {
            return listarDocumentosImpl(recordId);
        } catch (SharePointException e) {
            throw new AuraHandledException(e.getMessage());
        }
    }

    /** Implementacao sem AuraHandledException - chamavel de testes e de Execute Anonymous. */
    public static List<DocumentoDTO> listarDocumentosImpl(Id recordId) {
        if (recordId == null) {
            throw new SharePointException('recordId e obrigatorio.');
        }

        HttpRequest req = new HttpRequest();
        req.setEndpoint('callout:Graph_SharePoint/v1.0/drives/' + cfg().Drive_Id__c
            + '/root:/' + encodeCaminho(pastaDoRegistro(recordId))
            + ':/children?' + EXPAND_THUMBS);
        req.setMethod('GET');

        HttpResponse res = new Http().send(req);

        // Pasta ainda nao existe: nenhum upload foi feito para este registro.
        if (res.getStatusCode() == 404) {
            return new List<DocumentoDTO>();
        }
        if (res.getStatusCode() != 200) {
            throw new SharePointException('Erro ao listar documentos (HTTP '
                + res.getStatusCode() + '): ' + res.getBody());
        }

        Map<String, Object> body =
            (Map<String, Object>) JSON.deserializeUntyped(res.getBody());
        List<Object> itens = (List<Object>) body.get('value');

        List<DocumentoDTO> saida = new List<DocumentoDTO>();
        for (Object o : itens) {
            Map<String, Object> item = (Map<String, Object>) o;

            // Subpastas nao entram na lista.
            if (item.get('folder') != null) {
                continue;
            }

            DocumentoDTO d = new DocumentoDTO();
            d.id           = (String) item.get('id');
            d.nome         = (String) item.get('name');
            d.downloadUrl  = (String) item.get('@microsoft.graph.downloadUrl');
            d.modificadoEm = (String) item.get('lastModifiedDateTime');
            d.tamanhoBytes = item.get('size') == null
                ? 0
                : Long.valueOf(String.valueOf(item.get('size')));
            d.tamanho      = formatarTamanho(d.tamanhoBytes);

            Map<String, Object> file = (Map<String, Object>) item.get('file');
            d.mimeType = file == null ? null : (String) file.get('mimeType');
            d.previsualizavel = d.mimeType != null
                && (d.mimeType.startsWith('image/') || d.mimeType == 'application/pdf');
            d.icone = iconePara(d.mimeType, d.nome);
            d.thumbnailUrl = primeiraThumbnail(item);

            saida.add(d);
        }
        return saida;
    }

    /**
     * URL de pre-visualizacao, valida por poucos minutos, para embutir em iframe.
     * Exige o CSP Trusted Site com frame-src habilitado.
     */
    @AuraEnabled
    public static String obterUrlPreview(String itemId) {
        try {
            return obterUrlPreviewImpl(itemId);
        } catch (SharePointException e) {
            throw new AuraHandledException(e.getMessage());
        }
    }

    /** Implementacao sem AuraHandledException - chamavel de testes e de Execute Anonymous. */
    public static String obterUrlPreviewImpl(String itemId) {
        if (String.isBlank(itemId)) {
            throw new SharePointException('itemId e obrigatorio.');
        }

        HttpRequest req = new HttpRequest();
        req.setEndpoint('callout:Graph_SharePoint/v1.0/drives/' + cfg().Drive_Id__c
            + '/items/' + EncodingUtil.urlEncode(itemId, 'UTF-8') + '/preview');
        req.setMethod('POST');
        req.setHeader('Content-Type', 'application/json');
        req.setBody('{}');

        HttpResponse res = new Http().send(req);
        if (res.getStatusCode() != 200) {
            throw new SharePointException('Erro ao gerar pre-visualizacao (HTTP '
                + res.getStatusCode() + '): ' + res.getBody());
        }

        Map<String, Object> body =
            (Map<String, Object>) JSON.deserializeUntyped(res.getBody());
        return (String) body.get('getUrl');
    }

    // ================================ Exclusao ================================

    /** Nome da Custom Permission que libera a exclusao. */
    @TestVisible
    private static final String PERM_EXCLUIR = 'Excluir_Documento_SharePoint';

    /** O usuario atual pode excluir? Usado pelo LWC so para mostrar ou esconder o botao. */
    @AuraEnabled(cacheable=true)
    public static Boolean podeExcluir() {
        return FeatureManagement.checkPermission(PERM_EXCLUIR);
    }

    /**
     * Exclui um arquivo da pasta do registro.
     *
     * O arquivo vai para a lixeira do site no SharePoint, nao some de imediato:
     * ha 93 dias de retencao para recuperacao.
     */
    @AuraEnabled
    public static void excluirDocumento(Id recordId, String itemId) {
        try {
            excluirDocumentoImpl(recordId, itemId);
        } catch (SharePointException e) {
            throw new AuraHandledException(e.getMessage());
        }
    }

    /** Implementacao sem AuraHandledException - chamavel de testes e de Execute Anonymous. */
    public static void excluirDocumentoImpl(Id recordId, String itemId) {
        if (recordId == null || String.isBlank(itemId)) {
            throw new SharePointException('recordId e itemId sao obrigatorios.');
        }

        // Gate real. O LWC tambem esconde o botao, mas isso e so cosmetica:
        // a chamada Apex e invocavel diretamente do console do navegador.
        if (!FeatureManagement.checkPermission(PERM_EXCLUIR)) {
            throw new SharePointException(
                'Voce nao tem permissao para excluir documentos. '
                + 'Solicite o permission set "SharePoint Documento Excluir".');
        }

        // O itemId chega do browser. Sem esta checagem, bastaria trocar o id na
        // chamada para apagar qualquer arquivo da biblioteca inteira.
        confirmarQueItemPertenceAoRegistro(itemId, recordId);

        HttpRequest req = new HttpRequest();
        req.setEndpoint('callout:Graph_SharePoint/v1.0/drives/' + cfg().Drive_Id__c
            + '/items/' + EncodingUtil.urlEncode(itemId, 'UTF-8'));
        req.setMethod('DELETE');

        HttpResponse res = new Http().send(req);
        // 204 = removido. 404 = ja nao existe, resultado equivalente.
        if (res.getStatusCode() != 204 && res.getStatusCode() != 404) {
            throw new SharePointException('Erro ao excluir (HTTP '
                + res.getStatusCode() + '): ' + res.getBody());
        }

        // Remove o Documento_Sharepoint__c correspondente, se houver. Sem isso o
        // registro fica apontando para um arquivo que nao existe mais.
        List<Documento_Sharepoint__c> orfaos = [
            SELECT Id FROM Documento_Sharepoint__c
            WHERE Graph_Item_Id__c = :itemId
            LIMIT 200
        ];
        if (!orfaos.isEmpty()) {
            delete orfaos;
        }
    }

    /**
     * Confirma que o item esta dentro da pasta daquele registro, comparando o
     * parentReference devolvido pelo Graph com o caminho esperado.
     */
    private static void confirmarQueItemPertenceAoRegistro(String itemId, Id recordId) {
        HttpRequest req = new HttpRequest();
        req.setEndpoint('callout:Graph_SharePoint/v1.0/drives/' + cfg().Drive_Id__c
            + '/items/' + EncodingUtil.urlEncode(itemId, 'UTF-8')
            + '?$select=id,name,parentReference');
        req.setMethod('GET');

        HttpResponse res = new Http().send(req);
        if (res.getStatusCode() != 200) {
            throw new SharePointException('Arquivo nao encontrado (HTTP '
                + res.getStatusCode() + ').');
        }

        Map<String, Object> item =
            (Map<String, Object>) JSON.deserializeUntyped(res.getBody());
        Map<String, Object> pai = (Map<String, Object>) item.get('parentReference');
        String caminhoReal = pai == null ? null : (String) pai.get('path');
        if (String.isBlank(caminhoReal)) {
            throw new SharePointException('Nao foi possivel validar a origem do arquivo.');
        }

        // O Graph devolve algo como "/drives/b!.../root:/Pedidos/45952", com os
        // segmentos codificados. Decodifica antes de comparar.
        caminhoReal = EncodingUtil.urlDecode(caminhoReal, 'UTF-8');
        String esperado = '/root:/' + pastaDoRegistro(recordId);

        if (!caminhoReal.endsWith(esperado)) {
            throw new SharePointException(
                'Este arquivo nao pertence a pasta deste registro.');
        }
    }

    // ========================== Extensoes permitidas ==========================

    /**
     * Extensões aceitas, vindas de SharePoint_Config__mdt.Extensoes_Permitidas__c.
     *
     * Conjunto vazio significa "sem restrição" — é o estado de quem ainda não
     * preencheu o campo, e mantém o comportamento anterior à existência dele.
     * Mudar a lista é editar o Custom Metadata, sem deploy de código.
     */
    @TestVisible
    private static Set<String> extensoesPermitidas() {
        Set<String> saida = new Set<String>();
        String bruto = cfg().Extensoes_Permitidas__c;
        if (String.isBlank(bruto)) {
            return saida;
        }
        for (String parte : bruto.toLowerCase().split(',')) {
            String limpo = parte.trim().removeStart('.');
            if (String.isNotBlank(limpo)) {
                saida.add(limpo);
            }
        }
        return saida;
    }

    /** Extensões aceitas, ordenadas — o LWC usa para montar o accept do file input. */
    @AuraEnabled(cacheable=true)
    public static List<String> extensoesAceitas() {
        List<String> saida = new List<String>(extensoesPermitidas());
        saida.sort();
        return saida;
    }

    /** Extensão em minúsculas e sem ponto. String vazia quando não há extensão. */
    @TestVisible
    private static String extensaoDe(String fileName) {
        if (String.isBlank(fileName)) {
            return '';
        }
        // lastIndexOf: "relatorio.final.pdf" tem extensão pdf, não "final.pdf".
        Integer ponto = fileName.lastIndexOf('.');
        if (ponto < 0 || ponto == fileName.length() - 1) {
            return '';
        }
        return fileName.substring(ponto + 1).trim().toLowerCase();
    }

    @TestVisible
    private static void validarExtensao(String fileName) {
        Set<String> permitidas = extensoesPermitidas();
        if (permitidas.isEmpty()) {
            return;
        }

        String ext = extensaoDe(fileName);
        if (String.isBlank(ext)) {
            throw new SharePointException('O arquivo "' + fileName
                + '" não tem extensão. Tipos aceitos: ' + listaLegivel(permitidas) + '.');
        }
        if (!permitidas.contains(ext)) {
            throw new SharePointException('Tipo de arquivo não permitido: .' + ext
                + '. Tipos aceitos: ' + listaLegivel(permitidas) + '.');
        }
    }

    private static String listaLegivel(Set<String> extensoes) {
        List<String> ordenadas = new List<String>(extensoes);
        ordenadas.sort();
        return '.' + String.join(ordenadas, ', .');
    }

    // ========================= Mapeamento objeto -> pasta =========================

    @TestVisible
    private static Map<String, SharePoint_Pasta__mdt> mapaCache;

    /**
     * Mapeamento objeto -> pasta, indexado pelo API name do SObject.
     *
     * Vem de SharePoint_Pasta__mdt. Habilitar um objeto novo e criar um registro
     * lá, criar o lookup correspondente em Documento_Sharepoint__c e incluir o
     * objeto no targetConfig do LWC — nenhuma linha de Apex muda.
     */
    private static Map<String, SharePoint_Pasta__mdt> mapa() {
        if (mapaCache == null) {
            mapaCache = new Map<String, SharePoint_Pasta__mdt>();
            for (SharePoint_Pasta__mdt p : SharePoint_Pasta__mdt.getAll().values()) {
                if (String.isNotBlank(p.Objeto__c)) {
                    mapaCache.put(p.Objeto__c.toLowerCase(), p);
                }
            }
        }
        return mapaCache;
    }

    private static SharePoint_Pasta__mdt mapeamentoDe(Id recordId) {
        String objeto = recordId.getSobjectType().getDescribe().getName();
        SharePoint_Pasta__mdt p = mapa().get(objeto.toLowerCase());
        if (p == null) {
            throw new SharePointException('Objeto não habilitado para o SharePoint: '
                + objeto + '. Crie o registro correspondente em SharePoint_Pasta__mdt.');
        }
        if (String.isBlank(p.Pasta__c)) {
            throw new SharePointException(
                'Pasta raiz não configurada em SharePoint_Pasta__mdt para ' + objeto);
        }
        return p;
    }

    /** Objetos habilitados — usado pelo LWC para não renderizar onde não deve. */
    @AuraEnabled(cacheable=true)
    public static List<String> objetosHabilitados() {
        List<String> saida = new List<String>();
        for (SharePoint_Pasta__mdt p : mapa().values()) {
            saida.add(p.Objeto__c);
        }
        saida.sort();
        return saida;
    }

    /** Caminho da pasta do registro, relativo a raiz da biblioteca. */
    private static String pastaDoRegistro(Id recordId) {
        SharePoint_Pasta__mdt p = mapeamentoDe(recordId);
        String raiz = p.Pasta__c.removeStart('/').removeEnd('/');
        return raiz + '/' + nomeDoRegistro(recordId, p);
    }

    private static String primeiraThumbnail(Map<String, Object> item) {
        List<Object> thumbs = (List<Object>) item.get('thumbnails');
        if (thumbs == null || thumbs.isEmpty()) {
            return null;
        }
        Map<String, Object> conjunto = (Map<String, Object>) thumbs[0];
        for (String tamanho : new List<String>{ 'medium', 'small', 'large' }) {
            Map<String, Object> t = (Map<String, Object>) conjunto.get(tamanho);
            if (t != null && t.get('url') != null) {
                return (String) t.get('url');
            }
        }
        return null;
    }

    private static String formatarTamanho(Long bytes) {
        if (bytes < 1024)        { return bytes + ' B'; }
        if (bytes < 1024 * 1024) { return (bytes / 1024) + ' KB'; }
        Decimal mb = Decimal.valueOf(bytes) / (1024 * 1024);
        return mb.setScale(1) + ' MB';
    }

    private static String iconePara(String mimeType, String nome) {
        if (mimeType != null && mimeType.startsWith('image/')) { return 'doctype:image'; }
        if (mimeType == 'application/pdf')                     { return 'doctype:pdf'; }
        String n = nome == null ? '' : nome.toLowerCase();
        if (n.endsWith('.xlsx') || n.endsWith('.xls') || n.endsWith('.csv')) { return 'doctype:excel'; }
        if (n.endsWith('.docx') || n.endsWith('.doc'))                       { return 'doctype:word'; }
        if (n.endsWith('.pptx') || n.endsWith('.ppt'))                       { return 'doctype:ppt'; }
        if (n.endsWith('.zip')  || n.endsWith('.rar'))                       { return 'doctype:zip'; }
        if (n.endsWith('.xml'))                                              { return 'doctype:xml'; }
        if (mimeType != null && mimeType.startsWith('video/'))               { return 'doctype:video'; }
        if (mimeType != null && mimeType.startsWith('audio/'))               { return 'doctype:audio'; }
        return 'doctype:unknown';
    }

    // ========================== E-mail de NF-e / CC-e ==========================
    //
    // Os arquivos ja estao na pasta do registro no SharePoint, com o padrao
    // "NF 22914.pdf", "NF 22914.xml" e "NF 22914 - CCe 1.pdf". O Apex so
    // identifica quais sao fiscais e monta o e-mail; os bytes vem do browser
    // (que ja baixa pela downloadUrl pre-autorizada), sem Remote Site Setting
    // novo. Para o browser nao poder anexar qualquer coisa como se fosse nota,
    // cada anexo precisa existir na pasta com o mesmo nome e o mesmo tamanho.

    private static final Pattern PADRAO_NF =
        Pattern.compile('(?i)^NF[ _-]*(\\d+).*\\.(pdf|xml)$');

    /** Limites do envio sincrono: heap de 6 MB e corpo do request Aura. */
    @TestVisible private static final Integer MAX_BYTES_ANEXOS = 3 * 1024 * 1024;
    @TestVisible private static final Integer MAX_ANEXOS = 10;
    @TestVisible private static final Integer MAX_DESTINATARIOS = 10;

    public class AnexoFiscalDTO {
        @AuraEnabled public String id;
        @AuraEnabled public String nome;
        @AuraEnabled public String tipo;           // 'NF-e' ou 'CC-e'
        @AuraEnabled public Long   tamanhoBytes;
        @AuraEnabled public String downloadUrl;
    }

    public class DadosEmailNfeDTO {
        @AuraEnabled public String para;
        @AuraEnabled public String assunto;
        @AuraEnabled public String corpo;
        @AuraEnabled public List<AnexoFiscalDTO> anexos = new List<AnexoFiscalDTO>();
    }

    /** Anexo como o LWC o devolve: nome do arquivo + conteudo em base64. */
    public class AnexoEntrada {
        @AuraEnabled public String nome;
        @AuraEnabled public String base64;
    }

    /** 'NF-e', 'CC-e', ou null quando o arquivo nao e documento fiscal. */
    @TestVisible
    private static String tipoFiscal(String nome) {
        if (String.isBlank(nome) || !PADRAO_NF.matcher(nome).matches()) {
            return null;
        }
        return nome.toLowerCase().contains('cce') ? 'CC-e' : 'NF-e';
    }

    /** Numero da NF a partir do nome: "NF 22914 - CCe 1.pdf" -> "22914". */
    @TestVisible
    private static String numeroDaNf(String nome) {
        Matcher m = PADRAO_NF.matcher(nome == null ? '' : nome);
        return m.matches() ? m.group(1) : null;
    }

    /** Lista as NF-e/CC-e da pasta e propoe destinatario, assunto e corpo. */
    @AuraEnabled
    public static DadosEmailNfeDTO obterDadosEmailNfe(Id recordId) {
        try {
            return obterDadosEmailNfeImpl(recordId);
        } catch (SharePointException e) {
            throw new AuraHandledException(e.getMessage());
        }
    }

    public static DadosEmailNfeDTO obterDadosEmailNfeImpl(Id recordId) {
        DadosEmailNfeDTO saida = new DadosEmailNfeDTO();
        Set<String> numeros = new Set<String>();

        for (DocumentoDTO d : listarDocumentosImpl(recordId)) {
            String tipo = tipoFiscal(d.nome);
            if (tipo == null) {
                continue;
            }
            AnexoFiscalDTO a = new AnexoFiscalDTO();
            a.id           = d.id;
            a.nome         = d.nome;
            a.tipo         = tipo;
            a.tamanhoBytes = d.tamanhoBytes;
            a.downloadUrl  = d.downloadUrl;
            saida.anexos.add(a);
            numeros.add(numeroDaNf(d.nome));
        }

        // Ordem estavel: NF antes da CC-e, depois por nome.
        saida.anexos.sort(new OrdemAnexoFiscal());

        String pedido = null;
        String cliente = null;
        String objeto = recordId.getSobjectType().getDescribe().getName();
        if (objeto == 'Pedido__c') {
            // Dinamico: o controller serve varios objetos e nao deve depender
            // em tempo de compilacao dos campos de Pedido.
            List<SObject> ped = Database.query(
                'SELECT Name, NumNfe__c, IdeCli__r.Name, IdeCli__r.EmaNfe__c, '
                + 'IdeCli__r.EmaCli__c FROM Pedido__c WHERE Id = :recordId');
            if (!ped.isEmpty()) {
                pedido  = (String) ped[0].get('Name');
                // NumNfe__c nem sempre esta preenchido; o nome do arquivo vale.
                if (numeros.isEmpty() && ped[0].get('NumNfe__c') != null) {
                    numeros.add((String) ped[0].get('NumNfe__c'));
                }
                SObject conta = ped[0].getSObject('IdeCli__r');
                if (conta != null) {
                    cliente = (String) conta.get('Name');
                    String ema = (String) conta.get('EmaNfe__c');
                    saida.para = String.isNotBlank(ema) ? ema : (String) conta.get('EmaCli__c');
                }
            }
        }

        List<String> lista = new List<String>(numeros);
        lista.sort();
        String nfs = String.join(lista, ', ');

        saida.assunto = 'NF-e ' + nfs
            + (pedido == null ? '' : ' - Pedido ' + pedido)
            + ' - Vitória Stone';
        saida.corpo = 'Prezados' + (cliente == null ? '' : ' (' + cliente + ')') + ',\n\n'
            + 'Segue em anexo a NF-e ' + nfs
            + (pedido == null ? '' : ', referente ao pedido ' + pedido)
            + (temCce(saida.anexos) ? ', juntamente com a Carta de Correção Eletrônica (CC-e).' : '.')
            + '\n\nO XML acompanha o DANFE (PDF). Em caso de dúvida, é só responder este e-mail.'
            + '\n\nAtenciosamente,\n' + UserInfo.getName() + '\nVitória Stone';
        return saida;
    }

    private static Boolean temCce(List<AnexoFiscalDTO> anexos) {
        for (AnexoFiscalDTO a : anexos) {
            if (a.tipo == 'CC-e') {
                return true;
            }
        }
        return false;
    }

    private class OrdemAnexoFiscal implements System.Comparator<AnexoFiscalDTO> {
        public Integer compare(AnexoFiscalDTO x, AnexoFiscalDTO y) {
            if (x.tipo != y.tipo) {
                return x.tipo == 'NF-e' ? -1 : 1;
            }
            return x.nome.compareTo(y.nome);
        }
    }

    @AuraEnabled
    public static void enviarEmailNfe(Id recordId, String para, String cc,
                                      String assunto, String corpo,
                                      List<AnexoEntrada> anexos) {
        try {
            enviarEmailNfeImpl(recordId, para, cc, assunto, corpo, anexos);
        } catch (SharePointException e) {
            throw new AuraHandledException(e.getMessage());
        }
    }

    public static void enviarEmailNfeImpl(Id recordId, String para, String cc,
                                          String assunto, String corpo,
                                          List<AnexoEntrada> anexos) {
        if (recordId == null) {
            throw new SharePointException('recordId é obrigatório.');
        }
        List<String> destinatarios = enderecos(para, 'Para');
        List<String> copias = enderecos(cc, 'Cc');
        if (destinatarios.isEmpty()) {
            throw new SharePointException('Informe ao menos um destinatário.');
        }
        if (String.isBlank(assunto)) {
            throw new SharePointException('O assunto é obrigatório.');
        }
        if (anexos == null || anexos.isEmpty()) {
            throw new SharePointException('Selecione ao menos um anexo.');
        }
        if (anexos.size() > MAX_ANEXOS) {
            throw new SharePointException('No máximo ' + MAX_ANEXOS + ' anexos por e-mail.');
        }

        // Fonte da verdade: a pasta. Nome e tamanho do que veio do browser
        // precisam bater com o que esta la.
        Map<String, DocumentoDTO> naPasta = new Map<String, DocumentoDTO>();
        for (DocumentoDTO d : listarDocumentosImpl(recordId)) {
            if (tipoFiscal(d.nome) != null) {
                naPasta.put(d.nome, d);
            }
        }

        List<Messaging.EmailFileAttachment> arquivos = new List<Messaging.EmailFileAttachment>();
        Set<String> vistos = new Set<String>();
        Integer total = 0;
        for (AnexoEntrada a : anexos) {
            if (a == null || String.isBlank(a.nome) || String.isBlank(a.base64)) {
                throw new SharePointException('Anexo sem nome ou sem conteúdo.');
            }
            DocumentoDTO esperado = naPasta.get(a.nome);
            if (esperado == null) {
                throw new SharePointException('"' + a.nome
                    + '" não é uma NF-e/CC-e da pasta deste registro.');
            }
            if (!vistos.add(a.nome)) {
                throw new SharePointException('Anexo repetido: ' + a.nome);
            }

            Blob conteudo = EncodingUtil.base64Decode(a.base64);
            if (conteudo.size() != esperado.tamanhoBytes) {
                throw new SharePointException('"' + a.nome
                    + '" não confere com o arquivo do SharePoint ('
                    + conteudo.size() + ' x ' + esperado.tamanhoBytes + ' bytes). Tente novamente.');
            }
            total += conteudo.size();
            if (total > MAX_BYTES_ANEXOS) {
                throw new SharePointException('Anexos somam mais de '
                    + (MAX_BYTES_ANEXOS / 1024 / 1024) + ' MB. Envie em e-mails separados.');
            }

            Messaging.EmailFileAttachment f = new Messaging.EmailFileAttachment();
            f.setFileName(a.nome);
            f.setBody(conteudo);
            f.setContentType(a.nome.toLowerCase().endsWith('.xml')
                ? 'application/xml' : 'application/pdf');
            arquivos.add(f);
        }

        String usuarioEmail = UserInfo.getUserEmail();
        Messaging.SingleEmailMessage msg = new Messaging.SingleEmailMessage();
        msg.setToAddresses(destinatarios);
        if (!copias.isEmpty()) {
            msg.setCcAddresses(copias);
        }
        // Copia oculta para quem enviou: fica o comprovante na caixa dele.
        msg.setBccAddresses(new List<String>{ usuarioEmail });
        msg.setReplyTo(usuarioEmail);
        msg.setSenderDisplayName(UserInfo.getName());
        msg.setSubject(assunto.trim());
        String texto = String.isBlank(corpo) ? '' : corpo;
        msg.setPlainTextBody(texto);
        msg.setHtmlBody(texto.escapeHtml4().replace('\n', '<br>'));
        msg.setFileAttachments(arquivos);
        msg.setSaveAsActivity(false);

        List<Messaging.SendEmailResult> res =
            Messaging.sendEmail(new List<Messaging.SingleEmailMessage>{ msg }, false);
        if (!res[0].isSuccess()) {
            throw new SharePointException('Falha ao enviar o e-mail: '
                + res[0].getErrors()[0].getMessage());
        }
    }

    /** Separa por ; , ou espaco, valida o formato e limita a quantidade. */
    @TestVisible
    private static List<String> enderecos(String bruto, String campo) {
        List<String> saida = new List<String>();
        if (String.isBlank(bruto)) {
            return saida;
        }
        Pattern ema = Pattern.compile('^[A-Za-z0-9._%+\\-]+@[A-Za-z0-9.\\-]+\\.[A-Za-z]{2,}$');
        for (String p : bruto.split('[;,\\s]+')) {
            String e = p.trim();
            if (String.isBlank(e)) {
                continue;
            }
            if (!ema.matcher(e).matches()) {
                throw new SharePointException('E-mail inválido em ' + campo + ': ' + e);
            }
            saida.add(e);
        }
        if (saida.size() > MAX_DESTINATARIOS) {
            throw new SharePointException('No máximo ' + MAX_DESTINATARIOS
                + ' destinatários em ' + campo + '.');
        }
        return saida;
    }

    // ================================ Helpers ================================

    /**
     * Nome da pasta do registro.
     *
     * Por padrão usa Name. Quando SharePoint_Pasta__mdt.Campo_Nome__c está
     * preenchido, usa aquele campo — é o caso de Claim__c, cujo Name é texto
     * livre e repete entre registros, enquanto NumCla__c é autonumber. O nome
     * da pasta precisa ser único: dois registros com o mesmo Name gravariam
     * arquivos na mesma pasta e um veria os documentos do outro.
     */
    private static String nomeDoRegistro(Id recordId, SharePoint_Pasta__mdt p) {
        String objeto = recordId.getSobjectType().getDescribe().getName();
        String campo  = String.isBlank(p.Campo_Nome__c)
            ? 'Name'
            : p.Campo_Nome__c.trim();

        Schema.SObjectField token = recordId.getSobjectType()
            .getDescribe().fields.getMap().get(campo);
        if (token == null) {
            throw new SharePointException('Campo ' + campo + ' não existe em '
                + objeto + '. Corrija Campo_Nome__c em SharePoint_Pasta__mdt.');
        }
        if (!token.getDescribe().isAccessible()) {
            throw new SharePointException(
                'Sem acesso de leitura ao campo ' + objeto + '.' + campo + '.');
        }

        List<SObject> recs = Database.query(
            'SELECT ' + String.escapeSingleQuotes(campo)
            + ' FROM ' + objeto + ' WHERE Id = :recordId'
        );
        if (recs.isEmpty()) {
            throw new SharePointException(
                'Registro não encontrado ou sem acesso de leitura: ' + recordId);
        }

        // String.valueOf e nao cast: Campo_Nome__c pode apontar um campo
        // numerico ou de data, que estouraria um (String).
        Object valor = recs[0].get(campo);
        if (valor == null) {
            throw new SharePointException('Campo ' + objeto + '.' + campo
                + ' está vazio neste registro. A pasta do SharePoint precisa '
                + 'de um nome — preencha o campo antes de anexar documentos.');
        }
        return sanitizar(String.valueOf(valor));
    }

    /** SharePoint não aceita " * : < > ? / \ | # % no nome de arquivo ou pasta. */
    @TestVisible
    private static String sanitizar(String nome) {
        if (String.isBlank(nome)) {
            return 'sem-nome';
        }
        String limpo = nome.replaceAll('[\\"\\*:<>\\?/\\\\|#%]', '-').trim();
        return String.isBlank(limpo) ? 'sem-nome' : limpo;
    }

    /**
     * Codifica cada segmento do caminho separadamente.
     * urlEncode() aplicado ao caminho inteiro transformaria as barras em %2F e o
     * Graph trataria tudo como um único nome de arquivo.
     */
    @TestVisible
    private static String encodeCaminho(String caminho) {
        List<String> partes = new List<String>();
        for (String seg : caminho.split('/')) {
            partes.add(EncodingUtil.urlEncode(seg, 'UTF-8').replace('+', '%20'));
        }
        return String.join(partes, '/');
    }
}