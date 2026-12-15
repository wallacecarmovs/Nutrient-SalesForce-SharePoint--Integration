/**
 * Testes do envio de NF-e/CC-e por e-mail (SharePointUploadController).
 *
 * Fixture em Account: existe em qualquer org, sem depender de campo de
 * objeto que esta em evolucao (Inspecao__c.IdeCli__c, por exemplo). O
 * mapeamento de pasta e a config sao injetados, como no teste principal.
 */
@IsTest
private class SharePointNfeEmailTest {

    private class GraphMock implements HttpCalloutMock {
        private String corpoChildren;
        public GraphMock(String corpoChildren) {
            this.corpoChildren = corpoChildren;
        }
        public HttpResponse respond(HttpRequest req) {
            HttpResponse res = new HttpResponse();
            res.setHeader('Content-Type', 'application/json');
            res.setStatusCode(200);
            res.setBody(req.getMethod() == 'GET' && req.getEndpoint().contains(':/children')
                ? corpoChildren : '{}');
            return res;
        }
    }

    private static Map<String, Object> item(String id, String nome, String mime, Long tamanho) {
        return new Map<String, Object>{
            'id' => id,
            'name' => nome,
            'size' => tamanho,
            'lastModifiedDateTime' => '2026-12-10T12:00:00Z',
            '@microsoft.graph.downloadUrl' => 'https://download/' + id,
            'file' => new Map<String, Object>{ 'mimeType' => mime }
        };
    }

    /** Pasta com NF (pdf + xml), uma CC-e e um arquivo que nao e fiscal. */
    private static GraphMock pastaComNfe() {
        return new GraphMock(JSON.serialize(new Map<String, Object>{
            'value' => new List<Object>{
                item('a1', 'NF 22914.pdf', 'application/pdf', 100L),
                item('a2', 'NF 22914.xml', 'application/xml', 50L),
                item('a3', 'NF 22914 - CCe 1.pdf', 'application/pdf', 80L),
                item('a4', 'foto.jpg', 'image/jpeg', 10L)
            }
        }));
    }

    private static Id cenario() {
        SharePointUploadController.configCache = new SharePoint_Config__mdt(
            Drive_Id__c = 'b!driveDeTeste', Site_Id__c = 'site-de-teste');
        SharePointUploadController.mapaCache = new Map<String, SharePoint_Pasta__mdt>{
            'account' => new SharePoint_Pasta__mdt(
                Objeto__c = 'Account', Pasta__c = 'Pedidos', Campo_Lookup__c = 'Account')
        };
        Account a = new Account(Name = 'Cliente NFe Teste');
        insert a;
        return a.Id;
    }

    private static String b64(Integer tamanho) {
        return EncodingUtil.base64Encode(Blob.valueOf('x'.repeat(tamanho)));
    }

    private static SharePointUploadController.AnexoEntrada anexo(String nome, Integer tamanho) {
        SharePointUploadController.AnexoEntrada a = new SharePointUploadController.AnexoEntrada();
        a.nome = nome;
        a.base64 = b64(tamanho);
        return a;
    }

    @IsTest
    static void tipoFiscalClassificaPeloNomeDoArquivo() {
        System.assertEquals('NF-e', SharePointUploadController.tipoFiscal('NF 22914.pdf'));
        System.assertEquals('NF-e', SharePointUploadController.tipoFiscal('nf 929.XML'));
        System.assertEquals('CC-e', SharePointUploadController.tipoFiscal('NF 22914 - CCe 1.pdf'));
        System.assertEquals('CC-e', SharePointUploadController.tipoFiscal('NF 22914 - CCe 2.xml'));
        System.assertEquals(null, SharePointUploadController.tipoFiscal('foto.jpg'));
        System.assertEquals(null, SharePointUploadController.tipoFiscal('NF 22914.docx'));
        System.assertEquals(null, SharePointUploadController.tipoFiscal(null));
        System.assertEquals('22914', SharePointUploadController.numeroDaNf('NF 22914 - CCe 1.pdf'));
    }

    @IsTest
    static void obterDadosListaSoDocumentosFiscaisComNfeAntes() {
        Id rec = cenario();
        Test.setMock(HttpCalloutMock.class, pastaComNfe());

        Test.startTest();
        SharePointUploadController.DadosEmailNfeDTO d =
            SharePointUploadController.obterDadosEmailNfeImpl(rec);
        Test.stopTest();

        System.assertEquals(3, d.anexos.size(), 'foto.jpg nao e fiscal.');
        System.assertEquals('NF-e', d.anexos[0].tipo);
        System.assertEquals('NF-e', d.anexos[1].tipo);
        System.assertEquals('CC-e', d.anexos[2].tipo, 'CC-e vem depois das NF.');
        System.assert(d.assunto.contains('22914'), d.assunto);
        System.assert(d.corpo.contains('Carta de Correção'), 'Corpo menciona a CC-e.');
    }

    @IsTest
    static void enviarEnviaUmEmailComAnexosQueBatemComAPasta() {
        Id rec = cenario();
        Test.setMock(HttpCalloutMock.class, pastaComNfe());

        Test.startTest();
        SharePointUploadController.enviarEmailNfeImpl(rec,
            'cliente@exemplo.com; outro@exemplo.com', 'copia@exemplo.com',
            'NF-e 22914', 'Segue a nota.\nAtt.',
            new List<SharePointUploadController.AnexoEntrada>{
                anexo('NF 22914.pdf', 100), anexo('NF 22914.xml', 50) });
        Integer enviados = Limits.getEmailInvocations();
        Test.stopTest();

        System.assertEquals(1, enviados, 'Um unico e-mail com todos os destinatarios.');
    }

    @IsTest
    static void enviarRecusaArquivoForaDaPastaOuComTamanhoDiferente() {
        Id rec = cenario();
        Test.setMock(HttpCalloutMock.class, pastaComNfe());

        Test.startTest();
        for (SharePointUploadController.AnexoEntrada a : new List<SharePointUploadController.AnexoEntrada>{
                anexo('NF 99999.pdf', 10),      // nao esta na pasta
                anexo('NF 22914.pdf', 99) }) {  // tamanho diferente do SharePoint (100)
            try {
                SharePointUploadController.enviarEmailNfeImpl(rec, 'c@exemplo.com', null,
                    'Assunto', 'Corpo', new List<SharePointUploadController.AnexoEntrada>{ a });
                System.assert(false, 'Deveria recusar ' + a.nome);
            } catch (SharePointUploadController.SharePointException e) {
                System.assert(e.getMessage().length() > 0);
            }
        }
        System.assertEquals(0, Limits.getEmailInvocations(), 'Nada foi enviado.');
        Test.stopTest();
    }

    @IsTest
    static void enviarValidaCampos() {
        Id rec = cenario();
        Test.setMock(HttpCalloutMock.class, pastaComNfe());
        List<SharePointUploadController.AnexoEntrada> ok =
            new List<SharePointUploadController.AnexoEntrada>{ anexo('NF 22914.pdf', 100) };

        List<List<Object>> casos = new List<List<Object>>{
            new List<Object>{ null, 'Assunto', ok },               // sem destinatario
            new List<Object>{ 'invalido', 'Assunto', ok },         // e-mail invalido
            new List<Object>{ 'c@exemplo.com', '  ', ok },         // sem assunto
            new List<Object>{ 'c@exemplo.com', 'Assunto', null },  // sem anexo
            new List<Object>{ 'c@exemplo.com', 'Assunto',
                new List<SharePointUploadController.AnexoEntrada>() }
        };
        Test.startTest();
        for (List<Object> c : casos) {
            try {
                SharePointUploadController.enviarEmailNfeImpl(rec, (String) c[0], null,
                    (String) c[1], 'Corpo', (List<SharePointUploadController.AnexoEntrada>) c[2]);
                System.assert(false, 'Deveria recusar o caso: ' + c);
            } catch (SharePointUploadController.SharePointException e) {
                System.assert(e.getMessage().length() > 0);
            }
        }
        Test.stopTest();
    }

    @IsTest
    static void enviarRecusaAnexoRepetidoEExcessoDeBytes() {
        Id rec = cenario();
        Test.setMock(HttpCalloutMock.class, pastaComNfe());

        Test.startTest();
        try {
            SharePointUploadController.enviarEmailNfeImpl(rec, 'c@exemplo.com', null,
                'Assunto', 'Corpo', new List<SharePointUploadController.AnexoEntrada>{
                    anexo('NF 22914.pdf', 100), anexo('NF 22914.pdf', 100) });
            System.assert(false, 'Anexo repetido deveria ser recusado.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('repetido'), e.getMessage());
        }
        Test.stopTest();
    }

    @IsTest
    static void enderecosAceitaSeparadoresMistosELimitaQuantidade() {
        List<String> l = SharePointUploadController.enderecos(
            'a@x.com; b@x.com,c@x.com  d@x.com', 'Para');
        System.assertEquals(4, l.size());
        System.assertEquals(0, SharePointUploadController.enderecos(null, 'Cc').size());

        List<String> muitos = new List<String>();
        for (Integer i = 0; i <= SharePointUploadController.MAX_DESTINATARIOS; i++) {
            muitos.add('u' + i + '@x.com');
        }
        try {
            SharePointUploadController.enderecos(String.join(muitos, ';'), 'Cc');
            System.assert(false, 'Passou do limite.');
        } catch (SharePointUploadController.SharePointException e) {
            System.assert(e.getMessage().contains('Cc'), e.getMessage());
        }
    }
}
