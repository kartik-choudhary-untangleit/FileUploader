public with sharing class SharePointGraphClient {
    private static final String NAMED_CREDENTIAL = 'callout:SharePoint_Graph';
    private static final Integer TIMEOUT_MS = 20000;
    public static final Integer SIMPLE_UPLOAD_MAX_BYTES = 4 * 1024 * 1024;
    public static final Set<String> RESTRICTED_FILE_EXTENSIONS = new Set<String>{
        'exe', 'bat', 'cmd', 'scr'
    };

    public class DriveItem {
        public String id { get; set; }
        public String name { get; set; }
        public Long size { get; set; }
        public String lastModifiedDateTime { get; set; }
        public String lastModifiedBy { get; set; }
        public String webUrl { get; set; }
        public Boolean isFolder { get; set; }
    }

    public class DeltaItem {
        public String id { get; set; }
        public Boolean deleted { get; set; }
    }

    public class DeltaResult {
        public List<DeltaItem> items { get; set; }
        public String nextLink { get; set; }
        public String deltaLink { get; set; }
    }

    public class SharePointException extends Exception {}

    public static String createUploadSession(String driveId, String folderItemId, String fileName) {
        return createUploadSession(driveId, folderItemId, fileName, 'rename');
    }

    /** Creates a resumable upload session with the requested name-conflict behavior. */
    public static String createUploadSession(
        String driveId,
        String folderItemId,
        String fileName,
        String conflictBehavior
    ) {
        HttpRequest request = new HttpRequest();
        request.setEndpoint(NAMED_CREDENTIAL + '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8')
            + '/items/' + EncodingUtil.urlEncode(folderItemId, 'UTF-8') + ':/'
            + EncodingUtil.urlEncode(fileName, 'UTF-8').replace('+', '%20') + ':/createUploadSession');
        request.setMethod('POST');
        request.setHeader('Content-Type', 'application/json');
        request.setTimeout(TIMEOUT_MS);
        request.setBody('{"item":{"@microsoft.graph.conflictBehavior":"' +
            normalizeConflictBehavior(conflictBehavior) + '"}}');
        HttpResponse response = new Http().send(request);
        if (response.getStatusCode() < 200 || response.getStatusCode() >= 300) {
            throw new SharePointException('Could not create SharePoint upload session. HTTP '
                + response.getStatusCode() + ': ' + response.getBody());
        }
        Map<String, Object> body = (Map<String, Object>) JSON.deserializeUntyped(response.getBody());
        return (String) body.get('uploadUrl');
    }

    public static String getItemWebUrl(String driveId, String itemId) {
        HttpRequest request = new HttpRequest();
        request.setEndpoint(NAMED_CREDENTIAL + '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8')
            + '/items/' + EncodingUtil.urlEncode(itemId, 'UTF-8') + '?$select=webUrl');
        request.setMethod('GET');
        request.setHeader('Accept', 'application/json');
        request.setTimeout(TIMEOUT_MS);
        HttpResponse response = new Http().send(request);
        if (response.getStatusCode() == 404) return null;
        if (response.getStatusCode() != 200) {
            throw new SharePointException('Could not retrieve the SharePoint item URL. HTTP ' +
                response.getStatusCode() + ': ' + response.getBody());
        }
        Map<String, Object> body = (Map<String, Object>) JSON.deserializeUntyped(response.getBody());
        return (String) body.get('webUrl');
    }

    /** Returns Graph's short-lived, preauthenticated download URL for a file. */
    public static String getItemDownloadUrl(String driveId, String itemId) {
        if (String.isBlank(driveId) || String.isBlank(itemId)) return null;
        HttpRequest request = new HttpRequest();
        request.setEndpoint(
            NAMED_CREDENTIAL + '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8') +
            '/items/' + EncodingUtil.urlEncode(itemId, 'UTF-8')
        );
        request.setMethod('GET');
        request.setHeader('Accept', 'application/json');
        request.setTimeout(TIMEOUT_MS);
        HttpResponse response = new Http().send(request);
        if (response.getStatusCode() != 200) {
            throw new SharePointException('Could not retrieve the SharePoint file. HTTP ' +
                response.getStatusCode() + '.');
        }
        Map<String, Object> body = (Map<String, Object>) JSON.deserializeUntyped(response.getBody());
        return stringValue(body.get('@microsoft.graph.downloadUrl'));
    }

    /** Permanently deletes a file or folder from the configured SharePoint drive. */
    public static void deleteItem(String driveId, String itemId) {
        if (String.isBlank(driveId) || String.isBlank(itemId)) {
            throw new SharePointException('Drive ID and item ID are required.');
        }
        HttpRequest request = new HttpRequest();
        request.setEndpoint(
            NAMED_CREDENTIAL + '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8') +
            '/items/' + EncodingUtil.urlEncode(itemId, 'UTF-8')
        );
        request.setMethod('DELETE');
        request.setTimeout(TIMEOUT_MS);
        HttpResponse response = new Http().send(request);
        if (response.getStatusCode() != 202 && response.getStatusCode() != 204) {
            throw new SharePointException('Could not delete SharePoint file. HTTP ' +
                response.getStatusCode() + ': ' + response.getBody());
        }
    }

    public static String uploadChunk(String uploadUrl, Blob chunk, Long start, Long total) {
        if (String.isBlank(uploadUrl) || chunk == null || chunk.size() == 0 || start == null || total == null) {
            throw new SharePointException('Upload URL, chunk data, start position, and total size are required.');
        }
        HttpRequest request = new HttpRequest();
        request.setEndpoint(uploadUrl);
        request.setMethod('PUT');
        // Chunk contents are always binary. Do not infer a content type from
        // the filename: that keeps PDFs, Office files, images, XML, and CSV
        // on the exact same Microsoft Graph upload path.
        request.setHeader('Content-Type', 'application/octet-stream');
        request.setHeader('Content-Length', String.valueOf(chunk.size()));
        request.setHeader('Content-Range', 'bytes ' + start + '-' + (start + chunk.size() - 1) + '/' + total);
        request.setTimeout(TIMEOUT_MS);
        request.setBodyAsBlob(chunk);
        HttpResponse response = new Http().send(request);
        if (response.getStatusCode() < 200 || response.getStatusCode() >= 300) {
            throw new SharePointException('Could not upload SharePoint file chunk. HTTP '
                + response.getStatusCode() + ': ' + response.getBody());
        }
        return response.getBody();
    }

    /**
     * Returns a short-lived embeddable preview URL (Graph driveItem: preview)
     * suitable for an iframe. Works for PDFs, Office files, images and most
     * common formats; Graph returns an error for types it cannot render.
     */
    public static String getPreviewUrl(String driveId, String itemId) {
        if (String.isBlank(driveId) || String.isBlank(itemId)) {
            throw new SharePointException('Drive ID and item ID are required.');
        }
        HttpRequest request = new HttpRequest();
        request.setEndpoint(NAMED_CREDENTIAL + '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8')
            + '/items/' + EncodingUtil.urlEncode(itemId, 'UTF-8') + '/preview');
        request.setMethod('POST');
        request.setHeader('Content-Type', 'application/json');
        request.setHeader('Accept', 'application/json');
        request.setTimeout(TIMEOUT_MS);
        request.setBody('{}');
        HttpResponse response = new Http().send(request);
        if (response.getStatusCode() != 200) {
            throw new SharePointException('SharePoint cannot preview this file. HTTP '
                + response.getStatusCode() + '.');
        }
        Map<String, Object> body = (Map<String, Object>) JSON.deserializeUntyped(response.getBody());
        String previewUrl = stringValue(body.get('getUrl'));
        if (String.isBlank(previewUrl)) {
            throw new SharePointException('SharePoint did not return a preview for this file.');
        }
        return previewUrl;
    }

    public class DriveItemVersion {
        public String id { get; set; }
        public String lastModifiedDateTime { get; set; }
        public String lastModifiedBy { get; set; }
        public Long size { get; set; }
    }

    /**
     * Lists a file's version history. SharePoint keeps a new version every time
     * a file is uploaded with conflictBehavior=replace; the current version is
     * included in the list.
     */
    public static List<DriveItemVersion> listVersions(String driveId, String itemId) {
        if (String.isBlank(driveId) || String.isBlank(itemId)) {
            throw new SharePointException('Drive ID and item ID are required.');
        }
        HttpRequest request = new HttpRequest();
        request.setEndpoint(NAMED_CREDENTIAL + '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8')
            + '/items/' + EncodingUtil.urlEncode(itemId, 'UTF-8') + '/versions');
        request.setMethod('GET');
        request.setHeader('Accept', 'application/json');
        request.setTimeout(TIMEOUT_MS);
        HttpResponse response = new Http().send(request);
        if (response.getStatusCode() != 200) {
            throw new SharePointException('Could not load SharePoint file versions. HTTP '
                + response.getStatusCode() + ': ' + response.getBody());
        }
        Map<String, Object> body = (Map<String, Object>) JSON.deserializeUntyped(response.getBody());
        List<DriveItemVersion> versions = new List<DriveItemVersion>();
        List<Object> values = (List<Object>) body.get('value');
        if (values == null) return versions;
        for (Object value : values) {
            Map<String, Object> raw = (Map<String, Object>) value;
            DriveItemVersion version = new DriveItemVersion();
            version.id = stringValue(raw.get('id'));
            version.lastModifiedDateTime = stringValue(raw.get('lastModifiedDateTime'));
            version.lastModifiedBy = displayNameFrom(raw.get('lastModifiedBy'));
            version.size = longValue(raw.get('size'));
            versions.add(version);
        }
        return versions;
    }

    /**
     * Returns Graph's short-lived, pre-authenticated download URL for an older
     * file version. Graph answers /versions/{id}/content with a 302 redirect;
     * Apex does not follow redirects, so the Location header is the URL.
     */
    public static String getVersionDownloadUrl(String driveId, String itemId, String versionId) {
        if (String.isBlank(driveId) || String.isBlank(itemId) || String.isBlank(versionId)) {
            throw new SharePointException('Drive ID, item ID, and version ID are required.');
        }
        HttpRequest request = new HttpRequest();
        request.setEndpoint(NAMED_CREDENTIAL + '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8')
            + '/items/' + EncodingUtil.urlEncode(itemId, 'UTF-8')
            + '/versions/' + EncodingUtil.urlEncode(versionId, 'UTF-8') + '/content');
        request.setMethod('GET');
        request.setTimeout(TIMEOUT_MS);
        HttpResponse response = new Http().send(request);
        Integer status = response.getStatusCode();
        if ((status == 301 || status == 302 || status == 303 || status == 307)
            && String.isNotBlank(response.getHeader('Location'))) {
            return response.getHeader('Location');
        }
        throw new SharePointException('Could not retrieve the SharePoint file version. HTTP ' + status + '.');
    }

    public static DriveItem createFolder(
        String driveId,
        String parentItemId,
        String folderName
    ) {
        if (String.isBlank(driveId) ||
            String.isBlank(parentItemId) ||
            String.isBlank(folderName)) {
            throw new SharePointException('Drive ID, parent folder ID, and folder name are required.');
        }

        HttpRequest request = new HttpRequest();
        request.setEndpoint(
            NAMED_CREDENTIAL +
            '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8') +
            '/items/' + EncodingUtil.urlEncode(parentItemId, 'UTF-8') +
            '/children'
        );
        request.setMethod('POST');
        request.setHeader('Content-Type', 'application/json');
        request.setHeader('Accept', 'application/json');
        request.setTimeout(TIMEOUT_MS);

        request.setBody(JSON.serialize(new Map<String, Object>{
            'name' => folderName,
            'folder' => new Map<String, Object>(),
            '@microsoft.graph.conflictBehavior' => 'fail'
        }));

        HttpResponse response = new Http().send(request);

        if (response.getStatusCode() != 201) {
            throw new SharePointException(
                'Could not create SharePoint folder. HTTP ' +
                response.getStatusCode() + ': ' + response.getBody()
            );
        }

        return parseDriveItem(response.getBody());
    }

    public static String getFolderIdByName(
        String driveId,
        String parentFolderId,
        String folderName
    ) {
        if (String.isBlank(driveId) ||
            String.isBlank(parentFolderId) ||
            String.isBlank(folderName)) {
            return null;
        }

        String endpoint =
            NAMED_CREDENTIAL +
            '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8') +
            '/items/' + EncodingUtil.urlEncode(parentFolderId, 'UTF-8') +
            '/children?$select=id,name&$orderby=name';
        // Large parent folders are paginated by Graph. Searching only the
        // first page can make an existing folder look missing, then cause a
        // 409 nameAlreadyExists response on create.
        while (String.isNotBlank(endpoint)) {
            HttpRequest request = new HttpRequest();
            request.setEndpoint(endpoint);
            request.setMethod('GET');
            request.setHeader('Accept', 'application/json');
            request.setTimeout(TIMEOUT_MS);
            HttpResponse response = new Http().send(request);
            if (response.getStatusCode() == 404) return null;
            if (response.getStatusCode() != 200) {
                throw new SharePointException('Could not look up SharePoint folder. HTTP ' +
                    response.getStatusCode() + ': ' + response.getBody());
            }
            Map<String, Object> responseMap = (Map<String, Object>) JSON.deserializeUntyped(response.getBody());
            List<Object> items = (List<Object>) responseMap.get('value');
            if (items != null) {
                for (Object itemObj : items) {
                    Map<String, Object> itemMap = (Map<String, Object>) itemObj;
                    if (folderName == String.valueOf(itemMap.get('name'))) {
                        return String.valueOf(itemMap.get('id'));
                    }
                }
            }
            endpoint = responseMap.containsKey('@odata.nextLink')
                ? toNamedCredentialEndpoint(String.valueOf(responseMap.get('@odata.nextLink')))
                : null;
        }
        return null;
    }

    /** Returns the files directly inside an existing SharePoint folder. */
    public static List<DriveItem> listFiles(String driveId, String folderItemId) {
        List<DriveItem> children = listFolderContents(driveId, folderItemId);
        List<DriveItem> files = new List<DriveItem>();
        for (DriveItem child : children) {
            if (child.isFolder != true) files.add(child);
        }
        return files;
    }

    /** Returns both folders and files directly inside a SharePoint folder. */
    public static List<DriveItem> listFolderContents(String driveId, String folderItemId) {
        if (String.isBlank(driveId) || String.isBlank(folderItemId)) {
            throw new SharePointException('Drive ID and folder item ID are required.');
        }

        String endpoint =
            NAMED_CREDENTIAL +
            '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8') +
            '/items/' + EncodingUtil.urlEncode(folderItemId, 'UTF-8') +
            '/children?$select=id,name,size,lastModifiedDateTime,lastModifiedBy,webUrl,file,folder&$orderby=name';
        List<DriveItem> children = new List<DriveItem>();
        while (String.isNotBlank(endpoint)) {
            HttpRequest request = new HttpRequest();
            request.setEndpoint(endpoint);
            request.setMethod('GET');
            request.setHeader('Accept', 'application/json');
            request.setTimeout(TIMEOUT_MS);
            HttpResponse response = new Http().send(request);
            if (response.getStatusCode() != 200) {
                throw new SharePointException(
                    'Could not retrieve SharePoint files. HTTP ' +
                    response.getStatusCode() + ': ' + response.getBody()
                );
            }
            Map<String, Object> responseMap = (Map<String, Object>) JSON.deserializeUntyped(response.getBody());
            List<Object> values = (List<Object>) responseMap.get('value');
            if (values != null) {
                for (Object value : values) children.add(parseDriveItem((Map<String, Object>) value));
            }
            endpoint = responseMap.containsKey('@odata.nextLink')
                ? toNamedCredentialEndpoint(String.valueOf(responseMap.get('@odata.nextLink')))
                : null;
        }
        return children;
    }

    public static DeltaResult getDelta(String driveId, String deltaLink) {
        return getDelta(driveId, deltaLink, false);
    }

    /** Returns a DriveItem's immediate parent ID, or null only when Graph reports no parent. */
    public static String getParentItemId(String driveId, String itemId) {
        if (String.isBlank(driveId) || String.isBlank(itemId)) return null;
        HttpRequest request = new HttpRequest();
        request.setEndpoint(NAMED_CREDENTIAL + '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8') +
            '/items/' + EncodingUtil.urlEncode(itemId, 'UTF-8') + '?$select=parentReference');
        request.setMethod('GET'); request.setHeader('Accept', 'application/json'); request.setTimeout(TIMEOUT_MS);
        HttpResponse response = new Http().send(request);
        if (response.getStatusCode() == 404) return null;
        if (response.getStatusCode() != 200) throw new SharePointException(
            'Could not verify SharePoint item location. HTTP ' + response.getStatusCode() + ': ' + response.getBody());
        Map<String, Object> body = (Map<String, Object>) JSON.deserializeUntyped(response.getBody());
        Map<String, Object> parent = (Map<String, Object>) body.get('parentReference');
        return parent == null || parent.get('id') == null ? null : String.valueOf(parent.get('id'));
    }

    /** A new sync can request only a baseline token instead of replaying the entire drive. */
    public static DeltaResult getDelta(String driveId, String deltaLink, Boolean startAtLatest) {
        if (String.isBlank(driveId) && String.isBlank(deltaLink)) {
            throw new SharePointException('Drive ID or delta link is required.');
        }

        HttpRequest request = new HttpRequest();
        request.setEndpoint(String.isBlank(deltaLink)
            ? NAMED_CREDENTIAL + '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8') +
                '/root/delta' + (startAtLatest == true ? '?token=latest' : '')
            : toNamedCredentialEndpoint(deltaLink));
        request.setMethod('GET');
        request.setHeader('Accept', 'application/json');
        request.setTimeout(TIMEOUT_MS);

        HttpResponse response = new Http().send(request);
        if (response.getStatusCode() != 200) {
            throw new SharePointException(
                'Could not retrieve SharePoint changes. HTTP ' +
                response.getStatusCode() + ': ' + response.getBody()
            );
        }

        Map<String, Object> responseMap =
            (Map<String, Object>) JSON.deserializeUntyped(response.getBody());
        DeltaResult result = new DeltaResult();
        result.items = new List<DeltaItem>();
        result.nextLink = responseMap.containsKey('@odata.nextLink')
            ? String.valueOf(responseMap.get('@odata.nextLink')) : null;
        result.deltaLink = responseMap.containsKey('@odata.deltaLink')
            ? String.valueOf(responseMap.get('@odata.deltaLink')) : null;
        List<Object> values = (List<Object>) responseMap.get('value');
        if (values == null) return result;

        for (Object value : values) {
            Map<String, Object> itemMap = (Map<String, Object>) value;
            DeltaItem item = new DeltaItem();
            item.id = itemMap.containsKey('id') ? String.valueOf(itemMap.get('id')) : null;
            item.deleted = itemMap.containsKey('deleted') && itemMap.get('deleted') != null;
            result.items.add(item);
        }
        return result;
    }

    private static String toNamedCredentialEndpoint(String graphLink) {
        Integer schemeEnd = graphLink.indexOf('://');
        if (schemeEnd < 0) return graphLink;
        Integer pathStart = graphLink.indexOf('/', schemeEnd + 3);
        return pathStart >= 0 ? NAMED_CREDENTIAL + graphLink.substring(pathStart) : graphLink;
    }

    /**
     * Uploads a Salesforce File version to an existing SharePoint folder.
     * A file with the same name is replaced by Microsoft Graph.
     */
    public static DriveItem uploadFile(
        String driveId,
        String folderItemId,
        String fileName,
        Blob fileData
    ) {
        return uploadFile(driveId, folderItemId, fileName, fileData, 'rename');
    }

    /** Uploads a file with the requested Graph name-conflict behavior. */
    public static DriveItem uploadFile(
        String driveId,
        String folderItemId,
        String fileName,
        Blob fileData,
        String conflictBehavior
    ) {
        if (String.isBlank(driveId) ||
            String.isBlank(folderItemId) ||
            String.isBlank(fileName) ||
            fileData == null) {
            throw new SharePointException(
                'Drive ID, folder item ID, file name, and file data are required.'
            );
        }

        String extension = fileName.substringAfterLast('.').toLowerCase();
        if (String.isNotBlank(extension) && RESTRICTED_FILE_EXTENSIONS.contains(extension)) {
            throw new SharePointException('File type not allowed: ' + extension);
        }
        if (fileData.size() > SIMPLE_UPLOAD_MAX_BYTES) {
            throw new SharePointException('Files larger than 4 MB require a chunked upload session.');
        }

        String encodedFileName = EncodingUtil.urlEncode(fileName, 'UTF-8')
            .replace('+', '%20');

        HttpRequest request = new HttpRequest();
        request.setEndpoint(
            NAMED_CREDENTIAL +
            '/v1.0/drives/' + EncodingUtil.urlEncode(driveId, 'UTF-8') +
            '/items/' + EncodingUtil.urlEncode(folderItemId, 'UTF-8') +
            ':/' + encodedFileName +
            ':/content?@microsoft.graph.conflictBehavior=' +
            EncodingUtil.urlEncode(normalizeConflictBehavior(conflictBehavior), 'UTF-8')
        );
        request.setMethod('PUT');
        request.setHeader('Content-Type', 'application/octet-stream');
        request.setTimeout(TIMEOUT_MS);
        request.setBodyAsBlob(fileData);

        HttpResponse response = new Http().send(request);
        if (response.getStatusCode() != 200 && response.getStatusCode() != 201) {
            throw new SharePointException(
                'Could not upload SharePoint file. HTTP ' +
                response.getStatusCode() + ': ' + response.getBody()
            );
        }

        return parseDriveItem(response.getBody());
    }

    private static String normalizeConflictBehavior(String value) {
        String normalized = String.isBlank(value) ? 'rename' : value.toLowerCase();
        return new Set<String>{ 'rename', 'replace', 'fail' }.contains(normalized)
            ? normalized : 'rename';
    }

    /**
     * Graph DriveItem JSON includes nested objects (file, folder, lastModifiedBy).
     * Apex JSON.deserialize into DriveItem would throw "Illegal value for primitive"
     * because lastModifiedBy is a String on our class.
     */
    private static DriveItem parseDriveItem(String jsonBody) {
        return parseDriveItem((Map<String, Object>) JSON.deserializeUntyped(jsonBody));
    }

    private static DriveItem parseDriveItem(Map<String, Object> item) {
        DriveItem child = new DriveItem();
        child.id = stringValue(item.get('id'));
        child.name = stringValue(item.get('name'));
        child.size = longValue(item.get('size'));
        child.lastModifiedDateTime = stringValue(item.get('lastModifiedDateTime'));
        child.webUrl = stringValue(item.get('webUrl'));
        child.isFolder = item.get('folder') != null;
        child.lastModifiedBy = displayNameFrom(item.get('lastModifiedBy'));
        return child;
    }

    private static String stringValue(Object value) {
        return value == null ? null : String.valueOf(value);
    }

    private static Long longValue(Object value) {
        if (value == null) return null;
        if (value instanceof Long) return (Long) value;
        if (value instanceof Integer) return Long.valueOf(String.valueOf(value));
        if (value instanceof Decimal) return ((Decimal) value).longValue();
        try {
            return Long.valueOf(String.valueOf(value));
        } catch (Exception ignored) {
            return null;
        }
    }

    private static String displayNameFrom(Object lastModifiedBy) {
        if (!(lastModifiedBy instanceof Map<String, Object>)) return null;
        Map<String, Object> modifiedBy = (Map<String, Object>) lastModifiedBy;
        String userName = nestedDisplayName(modifiedBy.get('user'));
        if (String.isNotBlank(userName)) return userName;
        return nestedDisplayName(modifiedBy.get('application'));
    }

    private static String nestedDisplayName(Object identity) {
        if (!(identity instanceof Map<String, Object>)) return null;
        Object displayName = ((Map<String, Object>) identity).get('displayName');
        return displayName == null ? null : String.valueOf(displayName);
    }
}