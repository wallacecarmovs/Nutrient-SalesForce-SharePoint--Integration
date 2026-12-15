/**
 * Testes do SharePointUploadController.
 *
 * Nenhum callout real: GraphMock roteia por metodo + trecho do endpoint, porque
 * um mesmo teste encadeia chamadas diferentes ao Graph — excluir, por exemplo,
 * faz um GET de validacao antes do DELETE.
 *
 * As fixtures usam Inspecao__c: nao tem validation rule nem trigger, entao o
 * insert do teste nao depende de configuracao que alguem pode mudar na org.
 * Desde que Inspecao virou detalhe de Conta, cada fixture cria a Conta em
 * contaTeste() e grava IdeCli__c.
 *
 * cfg() e mapa() sao injetados na maioria dos testes. Ler o Custom Metadata real
 * tornaria o resultado refem de quem editou o registro por ultimo; a excecao e
 * mapeamentoConfiguradoNaOrgEValido(), que existe justamente para checar isso.
 */
@IsTest
private class SharePointUploadControllerTest {

    private static final String DRIVE = 'b!driveDeTeste';
    private static final String PASTA = 'Inspecoes';

    /** Inspecao e detalhe de Conta (IdeCli__c): toda fixture precisa de uma. */
    private static Id contaTeste() {
        Account a = new Account(Name = 'Cliente Inspecao Teste');
        insert a;
        return a.Id;
    }

    // ============================== Infraestrutura ==============================

    /**
     * Mock roteado. A chave e "METODO trecho-do-endpoint"; a primeira que casar
     * responde. Sem rota casando, devolve 200 com corpo vazio.
     */
    private class GraphMock implements HttpCalloutMock {
        private Map<String, Integer> status = new Map<String, Integer>();
        private Map<String, String> corpo = new Map<String, String>();
        private List<String> ordem = new List<String>();
        public List<HttpRequest> recebidas = new List<HttpRequest>();

        public GraphMock rota(String chave, Integer codigo, String body) {
            if (!status.containsKey(chave)) {
                ordem.add(chave);
            }
            status.put(chave, codigo);
            corpo.put(chave, body);
            return this;
        }

        public HttpResponse respond(HttpRequest req) {
            recebidas.add(req);
            HttpResponse res = new HttpResponse();
            res.setHeader('Content-Type', 'application/json');
            for (String chave : ordem) {
                List<String> partes = chave.split(' ', 2);
                if (req.getMethod() == partes[0]
                    && req.getEndpoint().contains(partes[1])) {
                    res.setStatusCode(status.get(chave));
                    res.setBody(corpo.get(chave));
                    return res;
                }
            }
            res.setStatusCode(200);
            res.setBody('{}');
            return res;
        }
    }

    /** Config injetada: evita depender do registro Default da org. */
    private static void injetarConfig(String extensoes) {
        SharePointUploadController.configCache = new SharePoint_Config__mdt(
            Drive_Id__c = DRIVE,
            Site_Id__c = 'site-de-teste',
            Extensoes_Permitidas__c = extensoes
        );
    }

    /** Mapeamento injetado para Inspecao__c. campoNome nulo = usa Name. */
    private static void injetarMapa(String pasta, String campoNome) {
        SharePointUploadController.mapaCache =
            new Map<String, SharePoint_Pasta__mdt>{
                'inspecao__c' => new SharePoint_Pasta__mdt(
                    Objeto__c = 'Inspecao__c',
                    Pasta__c = pasta,
                    Campo_Lookup__c = 'Inspecao__c',
                    Campo_Nome__c = campoNome
                )
            };
    }

    private static void cenarioPadrao() {
        injetarConfig('pdf,png,jpg,jpeg,mp4,doc,docx,xls,xlsx');
        injetarMapa(PASTA, null);
    }

    private static Inspecao__c novaInspecao() {
        Inspecao__c i = new Inspecao__c(IdeCli__c = contaTeste());
        insert i;
        // Name e AutoNumber: so existe depois do insert.
        return [SELECT Id, Name, NamI__c FROM Inspecao__c WHERE Id = :i.Id];
    }

    private static String corpoUploadSession() {
        return JSON.serialize(new Map<String, Object>{
            'uploadUrl' => 'https://graph.microsoft.com/upload/sessao-123'
        });
    }

    /** Um item de arquivo como o Graph devolve em /children. */
    private static Map<String, Object> itemArquivo(
            String id, String nome, String mime, Long tamanho) {
        return new Map<String, Object>{
            'id' => id,
            'name' => nome,
            'size' => tamanho,
            'lastModifiedDateTime' => '2026-08-27T12:00:00Z',
            '@microsoft.graph.downloadUrl' => 'https://download/' + id,
            'file' => new Map<String, Object>{ 'mimeType' => mime }
        };
    }

    // ========================= Extensoes: unidades puras =========================

    @IsTest
    static void extensaoDeIsolaOSufixoCorreto() {
        System.assertEquals('pdf',
            SharePointUploadController.extensaoDe('contrato.pdf'),
            'Extensao simples.');
        System.assertEquals('pdf',
            SharePointUploadController.extensaoDe('relatorio.final.PDF'),
            'Deve usar o ultimo ponto e normalizar para minusculo.');
        System.assertEquals('',
            SharePointUploadController.extensaoDe('arquivo-sem-extensao'),
            'Sem ponto nao ha extensao.');
        System.assertEquals('',
            SharePointUploadController.extensaoDe('termina-com-ponto.'),
            'Ponto final nao e extensao.');
        System.assertEquals('',
            SharePointUploadController.extensaoDe(null),
            'Nulo nao quebra.');
    }

    @IsTest
    static void validarExtensaoAceitaOQueEstaNaLista() {
        injetarConfig('pdf,png,jpg,jpeg,mp4,doc,docx,xls,xlsx');
        // Nao lanca: e isso que o teste verifica.
        SharePointUploadController.validarExtensao('nota.PDF');
        SharePointUploadController.validarExtensao('foto.jpeg');
        SharePointUploadController.validarExtensao('planilha.xlsx');
        SharePointUploadController.validarExtensao('video.mp4');
    }

    @IsTest
    static void validarExtensaoRecusaTipoForaDaLista() {
        injetarConfig('pdf,png');
        try {
            SharePointUploadController.validarExtensao('malware.exe');
            System.assert(false, 'Deveria ter recusado .exe.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('.exe'),
                'A mensagem deve citar a extensao recusada: ' + e.getMessage());
            System.assert(e.getMessage().contains('.pdf, .png'),
                'A mensagem deve listar os tipos aceitos: ' + e.getMessage());
        }
    }

    @IsTest
    static void validarExtensaoRecusaArquivoSemExtensao() {
        injetarConfig('pdf');
        try {
            SharePointUploadController.validarExtensao('anexo');
            System.assert(false, 'Arquivo sem extensao deveria ser recusado.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('não tem extensão'),
                'Mensagem inesperada: ' + e.getMessage());
        }
    }

    @IsTest
    static void configuracaoVaziaLiberaQualquerExtensao() {
        injetarConfig(null);
        SharePointUploadController.validarExtensao('qualquer.exe');
        System.assert(SharePointUploadController.extensoesAceitas().isEmpty(),
            'Sem configuracao, nenhuma extensao e anunciada ao LWC.');

        injetarConfig('   ');
        SharePointUploadController.validarExtensao('outro.bin');
    }

    @IsTest
    static void listaDeExtensoesToleraPontosEspacosEDuplicatas() {
        injetarConfig(' .PDF , pdf ,png,, .JPG ');
        List<String> aceitas = SharePointUploadController.extensoesAceitas();
        System.assertEquals(new List<String>{ 'jpg', 'pdf', 'png' }, aceitas,
            'Deve normalizar, remover vazios e duplicatas, e ordenar.');
    }

    // ============================== Upload session ==============================

    @IsTest
    static void criarUploadSessionDevolveUploadUrl() {
        cenarioPadrao();
        Inspecao__c insp = novaInspecao();
        GraphMock mock = new GraphMock()
            .rota('POST createUploadSession', 200, corpoUploadSession());
        Test.setMock(HttpCalloutMock.class, mock);

        Test.startTest();
        String url = SharePointUploadController.criarUploadSessionImpl(
            insp.Id, 'laudo.pdf', 1024);
        Test.stopTest();

        System.assertEquals('https://graph.microsoft.com/upload/sessao-123', url,
            'Deve devolver a uploadUrl do corpo da resposta.');
        String endpoint = mock.recebidas[0].getEndpoint();
        System.assert(endpoint.contains(DRIVE),
            'O endpoint deve usar o Drive_Id__c da config: ' + endpoint);
        System.assert(endpoint.contains(PASTA + '/' + insp.Name),
            'O caminho deve ser pasta-raiz/nome-do-registro: ' + endpoint);
        System.assert(endpoint.endsWith(':/createUploadSession'),
            'Endpoint inesperado: ' + endpoint);
    }

    @IsTest
    static void criarUploadSessionRecusaExtensaoAntesDoCallout() {
        cenarioPadrao();
        Inspecao__c insp = novaInspecao();
        GraphMock mock = new GraphMock();
        Test.setMock(HttpCalloutMock.class, mock);

        Test.startTest();
        try {
            SharePointUploadController.criarUploadSessionImpl(
                insp.Id, 'script.exe', 10);
            System.assert(false, 'Deveria ter recusado a extensao.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('não permitido'),
                'Mensagem inesperada: ' + e.getMessage());
        }
        Test.stopTest();

        System.assertEquals(0, mock.recebidas.size(),
            'Extensao invalida nao pode consumir callout.');
    }

    @IsTest
    static void criarUploadSessionExigeRecordIdEFileName() {
        cenarioPadrao();
        Inspecao__c insp = novaInspecao();

        try {
            SharePointUploadController.criarUploadSessionImpl(null, 'a.pdf', 1);
            System.assert(false, 'recordId nulo deveria falhar.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('obrigatórios'), e.getMessage());
        }

        try {
            SharePointUploadController.criarUploadSessionImpl(insp.Id, '  ', 1);
            System.assert(false, 'fileName em branco deveria falhar.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('obrigatórios'), e.getMessage());
        }
    }

    @IsTest
    static void criarUploadSessionPropagaErroHttp() {
        cenarioPadrao();
        Inspecao__c insp = novaInspecao();
        Test.setMock(HttpCalloutMock.class, new GraphMock()
            .rota('POST createUploadSession', 400, '{"error":"invalidRequest"}'));

        Test.startTest();
        try {
            SharePointUploadController.criarUploadSessionImpl(
                insp.Id, 'laudo.pdf', 1024);
            System.assert(false, 'HTTP 400 deveria virar excecao.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('400'),
                'A mensagem deve carregar o status: ' + e.getMessage());
            System.assert(e.getMessage().contains('invalidRequest'),
                'A mensagem deve carregar o corpo do erro: ' + e.getMessage());
        }
        Test.stopTest();
    }

    @IsTest
    static void nomeDeArquivoESanitizadoNoCaminho() {
        cenarioPadrao();
        Inspecao__c insp = novaInspecao();
        GraphMock mock = new GraphMock()
            .rota('POST createUploadSession', 200, corpoUploadSession());
        Test.setMock(HttpCalloutMock.class, mock);

        Test.startTest();
        SharePointUploadController.criarUploadSessionImpl(
            insp.Id, 'rela<to>rio:final?.pdf', 1024);
        Test.stopTest();

        String endpoint = EncodingUtil.urlDecode(
            mock.recebidas[0].getEndpoint(), 'UTF-8');
        System.assert(endpoint.contains('rela-to-rio-final-.pdf'),
            'Caracteres proibidos no SharePoint devem virar hifen: ' + endpoint);
    }

    // =========================== Registro do documento ===========================

    @IsTest
    static void registrarDocumentoPreencheLookupDoMapeamento() {
        cenarioPadrao();
        Inspecao__c insp = novaInspecao();

        Id docId = SharePointUploadController.registrarDocumentoImpl(
            insp.Id, 'laudo.pdf', 'https://sharepoint/laudo.pdf', 'item-1', 512);

        Documento_Sharepoint__c doc = [
            SELECT Nome_Arquivo__c, URL__c, Graph_Item_Id__c,
                   Tamanho_KB__c, Inspecao__c
            FROM Documento_Sharepoint__c WHERE Id = :docId
        ];
        System.assertEquals(insp.Id, doc.Inspecao__c,
            'O lookup vem de Campo_Lookup__c, nao de if/else.');
        System.assertEquals('laudo.pdf', doc.Nome_Arquivo__c);
        System.assertEquals('https://sharepoint/laudo.pdf', doc.URL__c);
        System.assertEquals('item-1', doc.Graph_Item_Id__c);
        System.assertEquals(512, doc.Tamanho_KB__c);
    }

    @IsTest
    static void registrarDocumentoOmiteUrlLongaDemais() {
        cenarioPadrao();
        Inspecao__c insp = novaInspecao();
        String urlEnorme = 'https://sharepoint/' + 'x'.repeat(300);

        Id docId = SharePointUploadController.registrarDocumentoImpl(
            insp.Id, 'a'.repeat(300) + '.pdf', urlEnorme, 'item-2', 1);

        Documento_Sharepoint__c doc = [
            SELECT Nome_Arquivo__c, URL__c, Graph_Item_Id__c
            FROM Documento_Sharepoint__c WHERE Id = :docId
        ];
        System.assertEquals(null, doc.URL__c,
            'URL acima de 255 e omitida: link truncado seria pior que ausente.');
        System.assertEquals('item-2', doc.Graph_Item_Id__c,
            'O registro continua recuperavel pelo Graph_Item_Id__c.');
        System.assertEquals(255, doc.Nome_Arquivo__c.length(),
            'Nome_Arquivo__c e Text(255) e deve ser abreviado.');
    }

    @IsTest
    static void registrarDocumentoExigeRecordId() {
        cenarioPadrao();
        try {
            SharePointUploadController.registrarDocumentoImpl(
                null, 'a.pdf', 'https://x', 'item', 1);
            System.assert(false, 'recordId nulo deveria falhar.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('obrigatório'), e.getMessage());
        }
    }

    // ================================= Listagem =================================

    @IsTest
    static void listarDocumentosMapeiaArquivosEIgnoraSubpastas() {
        cenarioPadrao();
        Inspecao__c insp = novaInspecao();

        Map<String, Object> pasta = new Map<String, Object>{
            'id' => 'pasta-1',
            'name' => 'subpasta',
            'folder' => new Map<String, Object>{ 'childCount' => 2 }
        };
        Map<String, Object> pdf = itemArquivo('i1', 'laudo.pdf', 'application/pdf', 2048L);
        Map<String, Object> img = itemArquivo('i2', 'foto.jpg', 'image/jpeg', 1048576L);
        img.put('thumbnails', new List<Object>{
            new Map<String, Object>{
                'medium' => new Map<String, Object>{ 'url' => 'https://thumb/i2' }
            }
        });
        Map<String, Object> zip = itemArquivo('i3', 'pacote.zip', null, null);
        zip.remove('file');

        Test.setMock(HttpCalloutMock.class, new GraphMock()
            .rota('GET :/children', 200, JSON.serialize(new Map<String, Object>{
                'value' => new List<Object>{ pasta, pdf, img, zip }
            })));

        Test.startTest();
        List<SharePointUploadController.DocumentoDTO> docs =
            SharePointUploadController.listarDocumentosImpl(insp.Id);
        Test.stopTest();

        System.assertEquals(3, docs.size(), 'A subpasta nao entra na lista.');

        System.assertEquals('laudo.pdf', docs[0].nome);
        System.assertEquals(2048, docs[0].tamanhoBytes);
        System.assertEquals(true, docs[0].previsualizavel, 'PDF e previsualizavel.');
        System.assertEquals('doctype:pdf', docs[0].icone);
        System.assertEquals('https://download/i1', docs[0].downloadUrl);

        System.assertEquals(true, docs[1].previsualizavel, 'Imagem e previsualizavel.');
        System.assertEquals('doctype:image', docs[1].icone);
        System.assertEquals('https://thumb/i2', docs[1].thumbnailUrl,
            'A primeira thumbnail disponivel deve ser usada.');

        System.assertEquals(0, docs[2].tamanhoBytes, 'size ausente vira zero.');
        System.assertEquals(false, docs[2].previsualizavel,
            'Sem mimeType nao ha previsualizacao.');
    }

    @IsTest
    static void listarDocumentosDevolveVazioQuandoPastaNaoExiste() {
        cenarioPadrao();
        Inspecao__c insp = novaInspecao();
        Test.setMock(HttpCalloutMock.class, new GraphMock()
            .rota('GET :/children', 404, '{"error":"itemNotFound"}'));

        Test.startTest();
        List<SharePointUploadController.DocumentoDTO> docs =
            SharePointUploadController.listarDocumentosImpl(insp.Id);
        Test.stopTest();

        System.assert(docs.isEmpty(),
            '404 significa "nenhum upload ainda", nao erro.');
    }

    @IsTest
    static void listarDocumentosPropagaErroHttp() {
        cenarioPadrao();
        Inspecao__c insp = novaInspecao();
        Test.setMock(HttpCalloutMock.class, new GraphMock()
            .rota('GET :/children', 500, '{"error":"serviceNotAvailable"}'));

        Test.startTest();
        try {
            SharePointUploadController.listarDocumentosImpl(insp.Id);
            System.assert(false, 'HTTP 500 deveria virar excecao.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('500'), e.getMessage());
        }
        Test.stopTest();
    }

    @IsTest
    static void listarDocumentosExigeRecordId() {
        cenarioPadrao();
        try {
            SharePointUploadController.listarDocumentosImpl(null);
            System.assert(false, 'recordId nulo deveria falhar.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('obrigatorio'), e.getMessage());
        }
    }

    // ============================== Pre-visualizacao ==============================

    @IsTest
    static void obterUrlPreviewDevolveGetUrl() {
        cenarioPadrao();
        Test.setMock(HttpCalloutMock.class, new GraphMock()
            .rota('POST /preview', 200,
                '{"getUrl":"https://sharepoint/preview/abc"}'));

        Test.startTest();
        String url = SharePointUploadController.obterUrlPreviewImpl('item-1');
        Test.stopTest();

        System.assertEquals('https://sharepoint/preview/abc', url);
    }

    @IsTest
    static void obterUrlPreviewExigeItemIdEPropagaErro() {
        cenarioPadrao();
        try {
            SharePointUploadController.obterUrlPreviewImpl('  ');
            System.assert(false, 'itemId em branco deveria falhar.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('obrigatorio'), e.getMessage());
        }

        Test.setMock(HttpCalloutMock.class, new GraphMock()
            .rota('POST /preview', 403, '{"error":"accessDenied"}'));
        Test.startTest();
        try {
            SharePointUploadController.obterUrlPreviewImpl('item-1');
            System.assert(false, 'HTTP 403 deveria virar excecao.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('403'), e.getMessage());
        }
        Test.stopTest();
    }

    // ================================= Exclusao =================================

    /**
     * Usuario com a custom permission de exclusao.
     *
     * O insert de User e o de Inspecao__c nao cabem na mesma transacao
     * (MIXED_DML_OPERATION); por isso o setup do usuario fica dentro de um
     * runAs, que isola o DML de setup.
     */
    private static Integer sequencia = 0;

    /**
     * Usuario novo com o mesmo perfil de quem roda o teste.
     *
     * O perfil e reaproveitado de proposito: nenhum perfil da org concede a
     * custom permission de exclusao — so o permission set concede — entao clonar
     * o perfil da o acesso a objeto que o teste precisa sem carregar a permissao
     * que ele quer controlar. Clonar tambem evita depender de nome de perfil,
     * que muda com o idioma da org, e de licenca livre em outro perfil.
     *
     * O insert de User e o de Inspecao__c nao cabem na mesma transacao
     * (MIXED_DML_OPERATION); por isso o setup fica dentro de um runAs, que
     * isola o DML de setup.
     */
    private static User novoUsuario(Boolean comPermissaoDeExclusao) {
        User u;
        System.runAs(new User(Id = UserInfo.getUserId())) {
            sequencia++;
            String sufixo = String.valueOf(DateTime.now().getTime()) + sequencia;
            u = new User(
                ProfileId = UserInfo.getProfileId(),
                LastName = 'Teste SharePoint',
                Email = 'teste.sharepoint@exemplo.invalid',
                Username = 'teste.sharepoint.' + sufixo + '@exemplo.invalid',
                Alias = 'tstsp',
                TimeZoneSidKey = UserInfo.getTimeZone().getID(),
                LocaleSidKey = UserInfo.getLocale(),
                EmailEncodingKey = 'UTF-8',
                LanguageLocaleKey = UserInfo.getLanguage()
            );
            insert u;

            if (comPermissaoDeExclusao) {
                List<PermissionSet> ps = [
                    SELECT Id FROM PermissionSet
                    WHERE Name = 'SharePoint_Documento_Excluir' LIMIT 1
                ];
                System.assert(!ps.isEmpty(),
                    'O permission set SharePoint_Documento_Excluir precisa estar '
                    + 'deployado para este teste valer.');
                insert new PermissionSetAssignment(
                    AssigneeId = u.Id, PermissionSetId = ps[0].Id);
            }
        }
        return u;
    }

    private static User usuarioComPermissaoDeExclusao() {
        return novoUsuario(true);
    }

    /**
     * Usuario sem a permissao. Nao da para usar o proprio usuario do teste: o
     * admin da org tem o permission set atribuido, e o gate passaria.
     */
    private static User usuarioSemPermissaoDeExclusao() {
        return novoUsuario(false);
    }

    /** Resposta do GET que confirma a pasta de origem do item. */
    private static String corpoItemNaPasta(String nomeDaPasta) {
        return JSON.serialize(new Map<String, Object>{
            'id' => 'item-1',
            'name' => 'laudo.pdf',
            'parentReference' => new Map<String, Object>{
                'path' => '/drives/' + DRIVE + '/root:/' + nomeDaPasta
            }
        });
    }

    @IsTest
    static void excluirExigeCustomPermission() {
        Inspecao__c insp;
        System.runAs(new User(Id = UserInfo.getUserId())) {
            cenarioPadrao();
            insp = novaInspecao();
        }
        User semPermissao = usuarioSemPermissaoDeExclusao();
        GraphMock mock = new GraphMock();

        System.runAs(semPermissao) {
            cenarioPadrao();
            Test.setMock(HttpCalloutMock.class, mock);
            Test.startTest();
            try {
                SharePointUploadController.excluirDocumentoImpl(insp.Id, 'item-1');
                System.assert(false, 'Sem a custom permission deveria falhar.');
            } catch (SharePointUploadController.SharePointException e) {
                System.assert(e.getMessage().contains('permissao')
                    || e.getMessage().contains('permissão'),
                    'Mensagem inesperada: ' + e.getMessage());
            }
            Test.stopTest();
        }

        System.assertEquals(0, mock.recebidas.size(),
            'O gate deve barrar antes de qualquer callout.');
    }

    @IsTest
    static void excluirExigeRecordIdEItemId() {
        cenarioPadrao();
        try {
            SharePointUploadController.excluirDocumentoImpl(null, null);
            System.assert(false, 'Argumentos nulos deveriam falhar.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('obrigatorios'), e.getMessage());
        }
    }

    @IsTest
    static void excluirRemoveArquivoERegistroCorrespondente() {
        Inspecao__c insp;
        System.runAs(new User(Id = UserInfo.getUserId())) {
            cenarioPadrao();
            insp = novaInspecao();
            insert new Documento_Sharepoint__c(
                Nome_Arquivo__c = 'laudo.pdf',
                Graph_Item_Id__c = 'item-1',
                Inspecao__c = insp.Id);
        }
        User u = usuarioComPermissaoDeExclusao();

        GraphMock mock = new GraphMock()
            .rota('GET parentReference', 200, corpoItemNaPasta(PASTA + '/' + insp.Name))
            .rota('DELETE /items/', 204, '');

        System.runAs(u) {
            cenarioPadrao();
            Test.setMock(HttpCalloutMock.class, mock);
            Test.startTest();
            SharePointUploadController.excluirDocumentoImpl(insp.Id, 'item-1');
            Test.stopTest();
        }

        System.assertEquals(0,
            [SELECT COUNT() FROM Documento_Sharepoint__c
             WHERE Graph_Item_Id__c = 'item-1'],
            'O registro orfao deve ser removido junto com o arquivo.');
        System.assertEquals(2, mock.recebidas.size(),
            'Um GET de validacao e um DELETE.');
    }

    @IsTest
    static void excluirRecusaItemDeOutraPasta() {
        Inspecao__c insp;
        System.runAs(new User(Id = UserInfo.getUserId())) {
            cenarioPadrao();
            insp = novaInspecao();
        }
        User u = usuarioComPermissaoDeExclusao();

        // Item existe, mas mora na pasta de outro registro.
        GraphMock mock = new GraphMock()
            .rota('GET parentReference', 200,
                corpoItemNaPasta(PASTA + '/OUTRO-REGISTRO'))
            .rota('DELETE /items/', 204, '');

        System.runAs(u) {
            cenarioPadrao();
            Test.setMock(HttpCalloutMock.class, mock);
            Test.startTest();
            try {
                SharePointUploadController.excluirDocumentoImpl(insp.Id, 'item-1');
                System.assert(false,
                    'Item de outra pasta nao pode ser excluido por este registro.');
            } catch (SharePointUploadController.SharePointException e) {
                System.assert(e.getMessage().contains('nao pertence'),
                    'Mensagem inesperada: ' + e.getMessage());
            }
            Test.stopTest();
        }

        for (HttpRequest req : mock.recebidas) {
            System.assertNotEquals('DELETE', req.getMethod(),
                'Nenhum DELETE pode sair quando a origem nao confere.');
        }
    }

    @IsTest
    static void excluirTrataItemInexistente() {
        Inspecao__c insp;
        System.runAs(new User(Id = UserInfo.getUserId())) {
            cenarioPadrao();
            insp = novaInspecao();
        }
        User u = usuarioComPermissaoDeExclusao();

        System.runAs(u) {
            cenarioPadrao();
            Test.setMock(HttpCalloutMock.class, new GraphMock()
                .rota('GET parentReference', 404, '{"error":"itemNotFound"}'));
            Test.startTest();
            try {
                SharePointUploadController.excluirDocumentoImpl(insp.Id, 'sumiu');
                System.assert(false, 'Item inexistente deveria falhar.');
            } catch (SharePointUploadController.SharePointException e) {
                System.assert(e.getMessage().contains('nao encontrado'),
                    'Mensagem inesperada: ' + e.getMessage());
            }
            Test.stopTest();
        }
    }

    @IsTest
    static void excluirAceita404NoDeleteComoSucesso() {
        Inspecao__c insp;
        System.runAs(new User(Id = UserInfo.getUserId())) {
            cenarioPadrao();
            insp = novaInspecao();
        }
        User u = usuarioComPermissaoDeExclusao();

        System.runAs(u) {
            cenarioPadrao();
            Test.setMock(HttpCalloutMock.class, new GraphMock()
                .rota('GET parentReference', 200,
                    corpoItemNaPasta(PASTA + '/' + insp.Name))
                .rota('DELETE /items/', 404, '{"error":"itemNotFound"}'));
            Test.startTest();
            // Arquivo ja nao existia: resultado equivalente ao 204, sem excecao.
            SharePointUploadController.excluirDocumentoImpl(insp.Id, 'item-1');
            Test.stopTest();
        }
    }

    @IsTest
    static void excluirPropagaErroHttpDoDelete() {
        Inspecao__c insp;
        System.runAs(new User(Id = UserInfo.getUserId())) {
            cenarioPadrao();
            insp = novaInspecao();
        }
        User u = usuarioComPermissaoDeExclusao();

        System.runAs(u) {
            cenarioPadrao();
            Test.setMock(HttpCalloutMock.class, new GraphMock()
                .rota('GET parentReference', 200,
                    corpoItemNaPasta(PASTA + '/' + insp.Name))
                .rota('DELETE /items/', 403, '{"error":"accessDenied"}'));
            Test.startTest();
            try {
                SharePointUploadController.excluirDocumentoImpl(insp.Id, 'item-1');
                System.assert(false, 'HTTP 403 deveria virar excecao.');
            } catch (SharePointUploadController.SharePointException e) {
                System.assert(e.getMessage().contains('403'), e.getMessage());
            }
            Test.stopTest();
        }
    }

    @IsTest
    static void excluirRecusaItemSemParentReference() {
        Inspecao__c insp;
        System.runAs(new User(Id = UserInfo.getUserId())) {
            cenarioPadrao();
            insp = novaInspecao();
        }
        User u = usuarioComPermissaoDeExclusao();

        System.runAs(u) {
            cenarioPadrao();
            Test.setMock(HttpCalloutMock.class, new GraphMock()
                .rota('GET parentReference', 200, '{"id":"item-1","name":"x.pdf"}'));
            Test.startTest();
            try {
                SharePointUploadController.excluirDocumentoImpl(insp.Id, 'item-1');
                System.assert(false, 'Sem parentReference nao da para validar.');
            } catch (SharePointUploadController.SharePointException e) {
                System.assert(e.getMessage().contains('validar a origem'),
                    'Mensagem inesperada: ' + e.getMessage());
            }
            Test.stopTest();
        }
    }

    @IsTest
    static void podeExcluirRefleteACustomPermission() {
        User semPermissao = usuarioSemPermissaoDeExclusao();
        System.runAs(semPermissao) {
            System.assertEquals(false, SharePointUploadController.podeExcluir(),
                'Sem o permission set, o botao de excluir nao deve aparecer.');
        }

        User comPermissao = usuarioComPermissaoDeExclusao();
        System.runAs(comPermissao) {
            System.assertEquals(true, SharePointUploadController.podeExcluir(),
                'Com o permission set atribuido, o botao deve aparecer.');
        }
    }

    // ========================= Nome da pasta do registro =========================

    @IsTest
    static void campoNomeAlternativoDefineAPastaDoRegistro() {
        injetarConfig('pdf');
        injetarMapa(PASTA, 'NamI__c');

        Inspecao__c insp = new Inspecao__c(IdeCli__c = contaTeste(), NamI__c = 'INSP-UNICO-42');
        insert insp;

        GraphMock mock = new GraphMock()
            .rota('POST createUploadSession', 200, corpoUploadSession());
        Test.setMock(HttpCalloutMock.class, mock);

        Test.startTest();
        SharePointUploadController.criarUploadSessionImpl(insp.Id, 'laudo.pdf', 1);
        Test.stopTest();

        String endpoint = EncodingUtil.urlDecode(
            mock.recebidas[0].getEndpoint(), 'UTF-8');
        System.assert(endpoint.contains(PASTA + '/INSP-UNICO-42'),
            'A pasta deve usar Campo_Nome__c, nao Name: ' + endpoint);
    }

    @IsTest
    static void campoNomeInexistenteFalhaComMensagemUtil() {
        injetarConfig('pdf');
        injetarMapa(PASTA, 'Campo_Que_Nao_Existe__c');
        Inspecao__c insp = novaInspecao();

        try {
            SharePointUploadController.criarUploadSessionImpl(insp.Id, 'a.pdf', 1);
            System.assert(false, 'Campo inexistente deveria falhar.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('Campo_Que_Nao_Existe__c'),
                'A mensagem deve nomear o campo: ' + e.getMessage());
            System.assert(e.getMessage().contains('Campo_Nome__c'),
                'A mensagem deve apontar onde corrigir: ' + e.getMessage());
        }
    }

    @IsTest
    static void campoNomeVazioNoRegistroFalhaAntesDoUpload() {
        injetarConfig('pdf');
        injetarMapa(PASTA, 'NamI__c');
        Inspecao__c insp = novaInspecao();   // NamI__c fica nulo

        try {
            SharePointUploadController.criarUploadSessionImpl(insp.Id, 'a.pdf', 1);
            System.assert(false, 'Campo vazio deveria falhar.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('vazio'),
                'Mensagem inesperada: ' + e.getMessage());
        }
    }

    @IsTest
    static void objetoSemMapeamentoERecusado() {
        injetarConfig('pdf');
        // Mapa so com Inspecao__c; Documento_Sharepoint__c fica de fora.
        injetarMapa(PASTA, null);
        Documento_Sharepoint__c doc = new Documento_Sharepoint__c(
            Nome_Arquivo__c = 'x.pdf');
        insert doc;

        try {
            SharePointUploadController.criarUploadSessionImpl(doc.Id, 'a.pdf', 1);
            System.assert(false, 'Objeto fora do mapeamento deveria falhar.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('habilitado'),
                'Mensagem inesperada: ' + e.getMessage());
            System.assert(e.getMessage().contains('SharePoint_Pasta__mdt'),
                'A mensagem deve dizer onde configurar: ' + e.getMessage());
        }
    }

    @IsTest
    static void pastaRaizEmBrancoERecusada() {
        injetarConfig('pdf');
        injetarMapa('   ', null);
        Inspecao__c insp = novaInspecao();

        try {
            SharePointUploadController.criarUploadSessionImpl(insp.Id, 'a.pdf', 1);
            System.assert(false, 'Pasta raiz em branco deveria falhar.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('Pasta raiz'),
                'Mensagem inesperada: ' + e.getMessage());
        }
    }

    @IsTest
    static void objetosHabilitadosVemDoMapeamento() {
        injetarMapa(PASTA, null);
        System.assertEquals(new List<String>{ 'Inspecao__c' },
            SharePointUploadController.objetosHabilitados(),
            'O LWC usa esta lista para nao renderizar onde nao ha mapeamento.');
    }

    // ============================ Bordas @AuraEnabled ============================

    @IsTest
    static void bordasAuraConvertemErroDeNegocio() {
        cenarioPadrao();
        Integer convertidas = 0;

        try {
            SharePointUploadController.criarUploadSession(null, null, null);
        } catch (AuraHandledException e) {
            convertidas++;
        }
        try {
            SharePointUploadController.registrarDocumento(null, null, null, null, null);
        } catch (AuraHandledException e) {
            convertidas++;
        }
        try {
            SharePointUploadController.listarDocumentos(null);
        } catch (AuraHandledException e) {
            convertidas++;
        }
        try {
            SharePointUploadController.obterUrlPreview(null);
        } catch (AuraHandledException e) {
            convertidas++;
        }
        try {
            SharePointUploadController.excluirDocumento(null, null);
        } catch (AuraHandledException e) {
            convertidas++;
        }

        System.assertEquals(5, convertidas,
            'Toda borda @AuraEnabled deve converter SharePointException em '
            + 'AuraHandledException — o LWC precisa da mensagem legivel.');
    }

    @IsTest
    static void cfgLeORegistroDefaultDaOrg() {
        SharePointUploadController.configCache = null;
        List<String> aceitas = SharePointUploadController.extensoesAceitas();
        System.assertNotEquals(null, aceitas,
            'cfg() deve resolver o registro Default deployado na org.');
    }

    // ==================== Sanidade do mapeamento real da org ====================

    /**
     * Le o Custom Metadata deployado e confere que cada registro aponta campos
     * que existem de fato. Erro de digitacao em Campo_Lookup__c ou Campo_Nome__c
     * so apareceria no primeiro upload do usuario; aqui aparece no deploy.
     */
    @IsTest
    static void mapeamentoConfiguradoNaOrgEValido() {
        Map<String, Schema.SObjectField> camposDoDocumento =
            Documento_Sharepoint__c.SObjectType.getDescribe().fields.getMap();

        for (SharePoint_Pasta__mdt p : SharePoint_Pasta__mdt.getAll().values()) {
            System.assert(String.isNotBlank(p.Objeto__c),
                'Registro ' + p.DeveloperName + ' sem Objeto__c.');
            System.assert(String.isNotBlank(p.Pasta__c),
                'Registro ' + p.DeveloperName + ' sem Pasta__c.');

            Schema.SObjectType tipo =
                Schema.getGlobalDescribe().get(p.Objeto__c.toLowerCase());
            System.assertNotEquals(null, tipo,
                'Objeto__c de ' + p.DeveloperName + ' nao existe: ' + p.Objeto__c);

            System.assert(
                camposDoDocumento.containsKey(p.Campo_Lookup__c.toLowerCase()),
                'Campo_Lookup__c de ' + p.DeveloperName
                + ' nao existe em Documento_Sharepoint__c: ' + p.Campo_Lookup__c);

            if (String.isNotBlank(p.Campo_Nome__c)) {
                Map<String, Schema.SObjectField> campos =
                    tipo.getDescribe().fields.getMap();
                System.assert(campos.containsKey(p.Campo_Nome__c.toLowerCase()),
                    'Campo_Nome__c de ' + p.DeveloperName + ' nao existe em '
                    + p.Objeto__c + ': ' + p.Campo_Nome__c);
            }
        }
    }
}
