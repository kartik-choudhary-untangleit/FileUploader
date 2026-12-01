/**
 * Focused tests for SharePointGraphClient folder, lookup, delta, and item
 * operations (create folder, paginated folder lookup, delta sync, delete,
 * download/web URLs). Complements LinkEaseControllerTest, which covers the
 * upload-session and version-history paths.
 */
@IsTest
private class SharePointGraphClientFolderTest {

    /** Routes each Graph call by method + endpoint so one mock can serve a whole test. */
    private class RoutingMock implements HttpCalloutMock {
        private Integer statusOverride;
        RoutingMock() {}
        RoutingMock(Integer statusOverride) { this.statusOverride = statusOverride; }

        public HttpResponse respond(HttpRequest request) {
            HttpResponse response = new HttpResponse();
            String endpoint = request.getEndpoint();
            String method = request.getMethod();
            if (statusOverride != null) {
                response.setStatusCode(statusOverride);
                response.setBody('{"error":{"message":"forced"}}');
                return response;
            }
            if (method == 'POST' && endpoint.endsWith('/items/parent-folder/children')) {
                System.assert(request.getBody().contains('"@microsoft.graph.conflictBehavior":"fail"'));
                response.setStatusCode(201);
                response.setBody('{"id":"new-folder","name":"Contracts","folder":{},' +
                    '"lastModifiedBy":{"user":{"displayName":"Graph User"}},"size":0}');
            } else if (method == 'GET' && endpoint.contains('/items/parent-folder/children') && !endpoint.contains('skiptoken')) {
                response.setStatusCode(200);
                response.setBody('{"value":[{"id":"a","name":"Alpha"}],' +
                    '"@odata.nextLink":"https://graph.microsoft.com/v1.0/drives/drive-id/items/parent-folder/children?$skiptoken=2"}');
            } else if (method == 'GET' && endpoint.contains('skiptoken=2')) {
                System.assert(endpoint.startsWith('callout:SharePoint_Graph/'), 'nextLink must be routed through the Named Credential.');
                response.setStatusCode(200);
                response.setBody('{"value":[{"id":"z","name":"Zulu"}]}');
            } else if (method == 'GET' && endpoint.contains('/root/delta')) {
                response.setStatusCode(200);
                response.setBody('{"value":[{"id":"kept"},{"id":"gone","deleted":{"state":"deleted"}}],' +
                    '"@odata.deltaLink":"https://graph.microsoft.com/v1.0/drives/drive-id/root/delta?token=next"}');
            } else if (method == 'DELETE') {
                response.setStatusCode(204);
            } else if (method == 'GET' && endpoint.endsWith('?$select=webUrl')) {
                response.setStatusCode(200);
                response.setBody('{"webUrl":"https://tenant.sharepoint.com/item"}');
            } else if (method == 'GET' && endpoint.endsWith('/items/file-1')) {
                response.setStatusCode(200);
                response.setBody('{"@microsoft.graph.downloadUrl":"https://download.example.test/file-1"}');
            } else {
                response.setStatusCode(404);
                response.setBody('{}');
            }
            return response;
        }
    }

    @IsTest
    static void createsAFolderAndParsesTheDriveItem() {
        Test.setMock(HttpCalloutMock.class, new RoutingMock());
        Test.startTest();
        SharePointGraphClient.DriveItem folder = SharePointGraphClient.createFolder('drive-id', 'parent-folder', 'Contracts');
        Test.stopTest();
        System.assertEquals('new-folder', folder.id);
        System.assertEquals(true, folder.isFolder);
        System.assertEquals('Graph User', folder.lastModifiedBy);
        System.assertEquals(0, folder.size);
    }

    @IsTest
    static void rejectsInvalidFolderCreation() {
        try {
            SharePointGraphClient.createFolder('drive-id', null, 'Contracts');
            System.assert(false, 'Expected a SharePointException.');
        } catch (SharePointGraphClient.SharePointException expected) {
            System.assert(expected.getMessage().contains('required'));
        }
        Test.setMock(HttpCalloutMock.class, new RoutingMock(409));
        Test.startTest();
        try {
            SharePointGraphClient.createFolder('drive-id', 'parent-folder', 'Contracts');
            System.assert(false, 'Expected a SharePointException.');
        } catch (SharePointGraphClient.SharePointException expected) {
            System.assert(expected.getMessage().contains('HTTP 409'));
        }
        Test.stopTest();
    }

    @IsTest
    static void findsAFolderOnALaterPage() {
        Test.setMock(HttpCalloutMock.class, new RoutingMock());
        Test.startTest();
        String firstPage = SharePointGraphClient.getFolderIdByName('drive-id', 'parent-folder', 'Alpha');
        String secondPage = SharePointGraphClient.getFolderIdByName('drive-id', 'parent-folder', 'Zulu');
        String missing = SharePointGraphClient.getFolderIdByName('drive-id', 'parent-folder', 'Missing');
        Test.stopTest();
        System.assertEquals('a', firstPage);
        System.assertEquals('z', secondPage, 'Folders on later Graph pages must be found.');
        System.assertEquals(null, missing);
        System.assertEquals(null, SharePointGraphClient.getFolderIdByName('drive-id', '', 'Alpha'));
    }

    @IsTest
    static void folderLookupHandlesMissingParentsAndErrors() {
        Test.setMock(HttpCalloutMock.class, new RoutingMock(404));
        System.assertEquals(null, SharePointGraphClient.getFolderIdByName('drive-id', 'gone', 'Alpha'));
        Test.setMock(HttpCalloutMock.class, new RoutingMock(500));
        try {
            SharePointGraphClient.getFolderIdByName('drive-id', 'parent-folder', 'Alpha');
            System.assert(false, 'Expected a SharePointException.');
        } catch (SharePointGraphClient.SharePointException expected) {
            System.assert(expected.getMessage().contains('HTTP 500'));
        }
    }

    @IsTest
    static void readsDeltaChangesIncludingDeletions() {
        Test.setMock(HttpCalloutMock.class, new RoutingMock());
        Test.startTest();
        SharePointGraphClient.DeltaResult result = SharePointGraphClient.getDelta('drive-id', null, true);
        Test.stopTest();
        System.assertEquals(2, result.items.size());
        System.assertEquals(false, result.items[0].deleted);
        System.assertEquals(true, result.items[1].deleted);
        System.assert(result.deltaLink.contains('token=next'));
        System.assertEquals(null, result.nextLink);
    }

    @IsTest
    static void deltaRequiresADriveOrLinkAndReportsErrors() {
        try {
            SharePointGraphClient.getDelta(null, null);
            System.assert(false, 'Expected a SharePointException.');
        } catch (SharePointGraphClient.SharePointException expected) {
            System.assert(expected.getMessage().contains('required'));
        }
        Test.setMock(HttpCalloutMock.class, new RoutingMock(503));
        try {
            SharePointGraphClient.getDelta(null, 'https://graph.microsoft.com/v1.0/drives/drive-id/root/delta?token=abc');
            System.assert(false, 'Expected a SharePointException.');
        } catch (SharePointGraphClient.SharePointException expected) {
            System.assert(expected.getMessage().contains('HTTP 503'));
        }
    }

    @IsTest
    static void deletesItemsAndReturnsUrls() {
        Test.setMock(HttpCalloutMock.class, new RoutingMock());
        Test.startTest();
        SharePointGraphClient.deleteItem('drive-id', 'file-1');
        String webUrl = SharePointGraphClient.getItemWebUrl('drive-id', 'file-1');
        String downloadUrl = SharePointGraphClient.getItemDownloadUrl('drive-id', 'file-1');
        Test.stopTest();
        System.assertEquals('https://tenant.sharepoint.com/item', webUrl);
        System.assertEquals('https://download.example.test/file-1', downloadUrl);
        System.assertEquals(null, SharePointGraphClient.getItemDownloadUrl('drive-id', ''));
    }

    @IsTest
    static void reportsItemOperationErrors() {
        try {
            SharePointGraphClient.deleteItem('', 'file-1');
            System.assert(false, 'Expected a SharePointException.');
        } catch (SharePointGraphClient.SharePointException expected) {
            System.assert(expected.getMessage().contains('required'));
        }
        Test.setMock(HttpCalloutMock.class, new RoutingMock(403));
        Integer failures = 0;
        try { SharePointGraphClient.deleteItem('drive-id', 'file-1'); } catch (SharePointGraphClient.SharePointException e) { failures++; }
        try { SharePointGraphClient.getItemWebUrl('drive-id', 'file-1'); } catch (SharePointGraphClient.SharePointException e) { failures++; }
        try { SharePointGraphClient.getItemDownloadUrl('drive-id', 'file-1'); } catch (SharePointGraphClient.SharePointException e) { failures++; }
        try { SharePointGraphClient.listVersions('drive-id', 'file-1'); } catch (SharePointGraphClient.SharePointException e) { failures++; }
        try { SharePointGraphClient.createUploadSession('drive-id', 'parent-folder', 'a.pdf'); } catch (SharePointGraphClient.SharePointException e) { failures++; }
        System.assertEquals(5, failures, 'Every non-success Graph response must raise a SharePointException.');
        Test.setMock(HttpCalloutMock.class, new RoutingMock(404));
        System.assertEquals(null, SharePointGraphClient.getItemWebUrl('drive-id', 'missing'));
    }
}
