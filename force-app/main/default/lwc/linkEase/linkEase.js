import { LightningElement, api } from 'lwc';
import { ShowToastEvent } from 'lightning/platformShowToastEvent';
import { notifyRecordUpdateAvailable } from 'lightning/uiRecordApi';
// Legacy Apex-proxied upload (file bytes were sent through Apex). Replaced by direct upload below.
// import uploadFile from '@salesforce/apex/LinkEaseController.uploadFile';
// import createUploadSession from '@salesforce/apex/LinkEaseController.createUploadSession';
// import uploadChunk from '@salesforce/apex/LinkEaseController.uploadChunk';
import createDirectUploadSessions from '@salesforce/apex/LinkEaseController.createDirectUploadSessions';
import getFolderTree from '@salesforce/apex/LinkEaseController.getFolderTree';
import getFolderContents from '@salesforce/apex/LinkEaseController.getFolderContents';
import requestFolderReconciliation from '@salesforce/apex/LinkEaseController.requestFolderReconciliation';
import getFileDownloadUrl from '@salesforce/apex/LinkEaseController.getFileDownloadUrl';
import deleteFiles from '@salesforce/apex/LinkEaseController.deleteFiles';
import getFileVersions from '@salesforce/apex/LinkEaseController.getFileVersions';
import getFileVersionDownloadUrl from '@salesforce/apex/LinkEaseController.getFileVersionDownloadUrl';
import getFilePreviewUrl from '@salesforce/apex/LinkEaseController.getFilePreviewUrl';

const DELETE_PREVIEW_LIMIT = 5;
const SYNC_CLOCK_INTERVAL_MS = 30000;
// Columns that sort newest/largest first on the first click.
const DESCENDING_FIRST_COLUMNS = ['modified', 'size'];

const MAX_FILE_SIZE_BYTES = 50 * 1024 * 1024;
// Legacy: 1.25 MB chunks sent through Apex.
// const UPLOAD_CHUNK_SIZE = 4 * 320 * 1024;
// Direct upload: Microsoft Graph accepts up to 60 MiB per PUT to an upload
// session URL, and non-final ranges must be a multiple of 320 KiB.
// 160 x 320 KiB = 50 MiB, so any file within MAX_FILE_SIZE_BYTES is sent in a
// single PUT. Larger files (if the limit is ever raised) go in 50 MiB ranges.
const DIRECT_UPLOAD_RANGE_SIZE = 160 * 320 * 1024;
const FOLDER_RETRY_DELAY_MS = 2500;
const MAX_FOLDER_RETRIES = 12;
const LIBRARY_ROOT = [
    { id: 'library-documents', name: 'Documents', isPrefix: true },
    { id: 'library-crm', name: 'CRM', isPrefix: true },
    { id: 'library-accounts', name: 'Accounts', isPrefix: true }
];

export default class LinkEase extends LightningElement {
    @api recordId;
    files = [];
    showUploadModal = false;
    isUploading = false;
    uploadStatus = '';
    rootFolder = null;
    currentFolder = null;
    path = [];
    isLoadingFiles = false;
    columnWidths = [];
    resizeState;
    isPreparingFolders = false;
    folderPreparationAttempts = 0;
    folderPreparationTimer;
    hasRequestedFolderReconciliation = false;
    selectedItemId;
    selectedItemName;
    selectedItemWebUrl;
    selectedItemIsFolder = false;
    selectedItemIds = [];
    isDeleting = false;
    searchTerm = '';
    activeFilter = 'all';
    viewMode = 'list';
    libraryErrorMessage = '';

    // Delete confirmation modal
    showDeleteModal = false;
    pendingDeleteIds = [];
    pendingDeleteItemNames = [];

    // Version history modal
    showVersionsModal = false;
    versionsFileId;
    versionsFileName = '';
    versions = [];
    isLoadingVersions = false;
    versionsError = '';
    shouldFocusModal = false;

    // Live SharePoint status (header pills): loading | synced | preparing | error
    syncState = 'loading';
    lastSyncedAt;
    syncErrorMessage = '';
    clockTick = 0;
    syncClockTimer;

    // Column sorting (folders always stay above files)
    sortBy = 'name';
    sortDirection = 'asc';

    // File preview modal
    showPreviewModal = false;
    previewFileId;
    previewFileName = '';
    previewFileWebUrl;
    previewUrl = '';
    isLoadingPreview = false;
    isPreviewFrameLoading = false;
    previewError = '';

    get hasFiles() {
        return this.files.length > 0;
    }

    get uploadComplete() {
        return this.hasFiles && this.files.every((file) => file.progress === 100);
    }

    get uploadCancelLabel() {
        return this.hasFiles && !this.isUploading ? 'Close' : 'Cancel';
    }

    get modalFiles() {
        return this.files.map((file) => {
            const isComplete = file.progress === 100;
            const isFailed = Boolean(file.failed);
            let statusLabel = 'Waiting…';
            if (isFailed) statusLabel = 'Upload failed';
            else if (isComplete) statusLabel = file.isNewVersion ? 'Saved as new version' : 'Uploaded';
            else if (file.progress > 0) statusLabel = `Uploading… ${file.progress}%`;
            return {
                ...file,
                progressStyle: `width: ${file.progress || 0}%;`,
                isComplete,
                isFailed,
                statusLabel,
                iconClass: this.getFileIconClass({ name: file.name }),
                rowClass: isFailed ? 'upload-row is-failed' : (isComplete ? 'upload-row is-complete' : 'upload-row')
            };
        });
    }

    get listViewButtonClass() { return this.isListView ? 'icon-button is-active' : 'icon-button'; }
    get gridViewButtonClass() { return this.isGridView ? 'icon-button is-active' : 'icon-button'; }

    // ----- Delete modal getters -----
    get deleteModalTitle() {
        const count = this.pendingDeleteIds.length;
        return count === 1 ? 'Delete this file?' : `Delete ${count} files?`;
    }
    get deleteButtonLabel() { return this.isDeleting ? 'Deleting…' : 'Delete'; }
    get pendingDeleteNames() { return this.pendingDeleteItemNames.slice(0, DELETE_PREVIEW_LIMIT); }
    get pendingDeleteMoreLabel() {
        const remaining = this.pendingDeleteItemNames.length - DELETE_PREVIEW_LIMIT;
        return remaining > 0 ? `and ${remaining} more` : '';
    }

    // ----- Sync / connection status -----
    get syncLabel() {
        // Reading clockTick makes LWC re-render this label every 30 seconds.
        if (this.clockTick < 0) return '';
        if (this.syncState === 'loading') return 'Syncing…';
        if (this.syncState === 'preparing') return 'Preparing folders…';
        if (this.syncState === 'error') return 'Sync failed';
        return `Updated ${this.formatRelativeTime(this.lastSyncedAt)}`;
    }
    get syncPillClass() { return `sync-pill sync-pill--${this.syncState}`; }
    get syncTitle() {
        if (this.syncState === 'error') return this.syncErrorMessage || 'Could not load files from SharePoint.';
        return this.lastSyncedAt ? `Last updated ${this.lastSyncedAt.toLocaleString()}` : '';
    }
    get connectionLabel() { return this.syncState === 'error' ? 'Connection issue' : 'Connected'; }
    get connectionClass() {
        return this.syncState === 'error' ? 'sharepoint-connected is-error' : 'sharepoint-connected';
    }
    get connectionTitle() {
        return this.syncState === 'error' ? (this.syncErrorMessage || 'SharePoint could not be reached.') : 'SharePoint connected';
    }
    get refreshButtonClass() { return this.isLoadingFiles ? 'icon-button is-spinning' : 'icon-button'; }

    // ----- Sorting -----
    get sortHeaders() {
        const header = (key) => {
            const isActive = this.sortBy === key;
            const ascending = this.sortDirection === 'asc';
            return {
                ariaSort: isActive ? (ascending ? 'ascending' : 'descending') : 'none',
                iconName: ascending ? 'utility:arrowup' : 'utility:arrowdown',
                isActive,
                className: isActive ? 'sort-button is-active' : 'sort-button'
            };
        };
        return {
            name: header('name'),
            type: header('type'),
            modified: header('modified'),
            modifiedBy: header('modifiedBy'),
            size: header('size')
        };
    }

    // ----- Preview modal getters -----
    get showPreviewFrame() { return Boolean(this.previewUrl) && !this.previewError; }
    get showPreviewSpinner() { return this.isLoadingPreview || (this.showPreviewFrame && this.isPreviewFrameLoading); }
    get previewFrameTitle() { return `Preview of ${this.previewFileName}`; }

    // ----- Version modal getters -----
    get hasVersions() { return !this.isLoadingVersions && this.versions.length > 0; }
    get showNoVersions() { return !this.isLoadingVersions && !this.versionsError && this.versions.length === 0; }
    get versionRows() {
        return this.versions.map((version) => ({
            ...version,
            modifiedLabel: this.formatDateTime(version.lastModifiedDateTime),
            byLabel: version.lastModifiedBy || 'Unknown',
            sizeLabel: this.formatFileSize(version.size) || '--',
            downloadLabel: `Download version ${version.id}`,
            rowClass: version.isCurrent ? 'version-row is-current' : 'version-row'
        }));
    }

    get uploadDisabled() {
        return this.isUploading || !this.hasFiles || !this.recordId || !this.canUploadToCurrentFolder;
    }

    get isAccountRecord() {
        return this.recordId?.startsWith('001');
    }

    get canUploadToCurrentFolder() {
        return !this.isAccountRecord || this.currentFolder?.id === this.rootFolder?.id;
    }

    get currentFolderLabel() {
        return this.currentFolder?.name || 'the current folder';
    }

    get downloadDisabled() {
        return this.selectedItemIds.length !== 1 || this.selectedItemIsFolder;
    }

    get selectedFileIds() {
        return this.libraryRows
            .filter((item) => this.selectedItemIds.includes(item.id) && !item.isFolder)
            .map((item) => item.id);
    }

    get deleteDisabled() {
        return this.isDeleting || this.selectedFileIds.length === 0;
    }

    get allFilesSelected() {
        const fileIds = (this.currentFolder?.children || [])
            .filter((item) => !item.isFolder)
            .map((item) => item.id);
        return fileIds.length > 0 && fileIds.every((id) => this.selectedItemIds.includes(id));
    }

    get folderPreparationMessage() {
        return 'Preparing your SharePoint folders. This page will update automatically.';
    }

    get currentFileCount() {
        return (this.currentFolder?.children || []).filter((item) => !item.isFolder).length;
    }

    get currentFolderSize() {
        return (this.currentFolder?.children || []).reduce((total, item) => total + (item.isFolder ? 0 : (item.size || 0)), 0);
    }

    get currentFolderSizeLabel() { return this.formatFileSize(this.currentFolderSize); }
    get selectedCount() { return this.selectedFileIds.length; }
    get showBulkActions() { return this.selectedCount > 0; }
    get showBulkDownload() { return this.selectedCount === 1 && !this.selectedItemIsFolder; }
    get isListView() { return this.viewMode === 'list'; }
    get isGridView() { return this.viewMode === 'grid'; }
    get filterOptions() {
        return [
            { key: 'all', label: 'All', className: this.activeFilter === 'all' ? 'filter-chip is-active' : 'filter-chip' },
            // PDF and Excel filters hidden for now: other types (Word, images, etc.) had no
            // filter, which was confusing. Uncomment to restore.
            // { key: 'pdf', label: 'PDF', className: this.activeFilter === 'pdf' ? 'filter-chip is-active' : 'filter-chip' },
            // { key: 'excel', label: 'Excel', className: this.activeFilter === 'excel' ? 'filter-chip is-active' : 'filter-chip' },
            { key: 'files', label: 'Files', className: this.activeFilter === 'files' ? 'filter-chip is-active' : 'filter-chip' },
            { key: 'folders', label: 'Folders', className: this.activeFilter === 'folders' ? 'filter-chip is-active' : 'filter-chip' }
        ];
    }

    get breadcrumbs() {
        // const crumbs = [...LIBRARY_ROOT, ...this.path];
        const crumbs = [ ...this.path];
        return crumbs.map((crumb, index) => ({
            ...crumb,
            isCurrent: index === crumbs.length - 1,
            isLast: index === crumbs.length - 1
        }));
    }

    get libraryRows() {
        const searchTerm = this.searchTerm.trim().toLowerCase();
        const children = (this.currentFolder?.children || []).filter((item) => {
            const extension = this.getFileType(item).toLowerCase();
            // all = files + folders, files = everything except folders, folders = folders only
            const matchesFilter = this.activeFilter === 'all'
                || (this.activeFilter === 'files' && !item.isFolder)
                || (this.activeFilter === 'folders' && item.isFolder)
                || (this.activeFilter === 'pdf' && extension === 'pdf')
                || (this.activeFilter === 'excel' && ['xls', 'xlsx', 'csv'].includes(extension));
            return matchesFilter && (!searchTerm || (item.name || '').toLowerCase().includes(searchTerm));
        });
        return [...children]
            .sort((left, right) => this.compareItems(left, right))
            .map((item) => ({
                ...item,
                modifiedLabel: this.formatModified(item.lastModifiedDateTime),
                fileType: this.getFileType(item),
                fileIconClass: this.getFileIconClass(item),
                sizeLabel: item.isFolder ? '--' : this.formatFileSize(item.size),
                isSelected: this.selectedItemIds.includes(item.id),
                rowClass: this.selectedItemIds.includes(item.id) ? 'is-selected' : '',
                tileClass: this.selectedItemIds.includes(item.id) ? 'file-tile is-selected' : 'file-tile',
                versionsLabel: `Version history for ${item.name}`,
                previewLabel: `Preview ${item.name}`
            }));
    }

    get hasLibraryRows() {
        return !this.isLoadingFiles && this.libraryRows.length > 0;
    }

    get showNoFilesMessage() {
        return !this.isLoadingFiles && this.currentFolder != null && this.libraryRows.length === 0;
    }

    get columnStyles() {
        return [0, 1, 2, 3, 4, 5].map((index) => ({
            index,
            style: this.columnWidths[index] ? `width: ${this.columnWidths[index]}px;` : ''
        }));
    }

    get tableStyle() {
        return this.columnWidths.length ? `width: ${this.columnWidths.reduce((total, width) => total + width, 0)}px;` : '';
    }

    compareItems(left, right) {
        // Folders always stay above files, whatever the sort column.
        if (Boolean(left.isFolder) !== Boolean(right.isFolder)) return left.isFolder ? -1 : 1;
        const direction = this.sortDirection === 'asc' ? 1 : -1;
        const leftValue = this.getSortValue(left);
        const rightValue = this.getSortValue(right);
        const result = typeof leftValue === 'number'
            ? leftValue - rightValue
            : String(leftValue).localeCompare(String(rightValue), undefined, { numeric: true, sensitivity: 'base' });
        if (result === 0 && this.sortBy !== 'name') {
            // Stable, predictable tie-break: name A-Z.
            return (left.name || '').localeCompare(right.name || '', undefined, { numeric: true, sensitivity: 'base' });
        }
        return result * direction;
    }

    getSortValue(item) {
        switch (this.sortBy) {
            case 'type': return this.getFileType(item).toLowerCase();
            case 'modified': return item.lastModifiedDateTime ? Date.parse(item.lastModifiedDateTime) || 0 : 0;
            case 'modifiedBy': return (item.lastModifiedBy || '').toLowerCase();
            case 'size': return item.isFolder ? 0 : (item.size || 0);
            default: return (item.name || '').toLowerCase();
        }
    }

    handleSort(event) {
        const key = event.currentTarget.dataset.sort;
        if (!key) return;
        if (this.sortBy === key) {
            this.sortDirection = this.sortDirection === 'asc' ? 'desc' : 'asc';
        } else {
            this.sortBy = key;
            this.sortDirection = DESCENDING_FIRST_COLUMNS.includes(key) ? 'desc' : 'asc';
        }
    }

    getFileType(item) {
        if (item.isFolder) return 'Folder';
        const name = item.name || '';
        const extensionIndex = name.lastIndexOf('.');
        return extensionIndex > 0 && extensionIndex < name.length - 1
            ? name.slice(extensionIndex + 1).toUpperCase()
            : 'File';
    }

    getFileIconClass(item) {
        if (item.isFolder) return 'folder-icon';
        const extension = this.getFileType(item).toLowerCase();
        if (extension === 'csv' || extension === 'xls' || extension === 'xlsx') return 'file-icon file-icon--excel';
        if (extension === 'pdf') return 'file-icon file-icon--pdf';
        if (extension === 'doc' || extension === 'docx') return 'file-icon file-icon--word';
        if (extension === 'ppt' || extension === 'pptx') return 'file-icon file-icon--powerpoint';
        return 'file-icon file-icon--generic';
    }

    connectedCallback() {
        this.loadRootFolder();
        // Keeps "Updated x min ago" current without reloading files.
        // eslint-disable-next-line @lwc/lwc/no-async-operation
        this.syncClockTimer = setInterval(() => { this.clockTick += 1; }, SYNC_CLOCK_INTERVAL_MS);
    }

    renderedCallback() {
        // Move focus into a newly opened modal so Escape and Tab work immediately.
        if (!this.shouldFocusModal) return;
        const modal = this.template.querySelector('.le-modal');
        if (modal) {
            modal.focus();
            this.shouldFocusModal = false;
        }
    }

    handleModalKeydown(event) {
        if (event.key !== 'Escape') return;
        event.stopPropagation();
        if (this.showDeleteModal) this.cancelDelete();
        else if (this.showVersionsModal) this.closeVersionsModal();
        else if (this.showPreviewModal) this.closePreviewModal();
        else if (this.showUploadModal) this.closeUploadModal();
    }

    disconnectedCallback() {
        this.stopColumnResize();
        this.clearFolderPreparationRetry();
        if (this.syncClockTimer) clearInterval(this.syncClockTimer);
        this.syncClockTimer = undefined;
    }

    handleResizeStart(event) {
        event.preventDefault();
        const table = this.template.querySelector('.library-table');
        if (!table) return;

        const widths = Array.from(table.querySelectorAll('th')).map((header) => header.getBoundingClientRect().width);
        const index = Number(event.currentTarget.dataset.index);
        this.resizeState = { index, startX: event.clientX, widths };
        this.handleResizeMoveBound = this.handleResizeMove.bind(this);
        this.stopColumnResizeBound = this.stopColumnResize.bind(this);
        window.addEventListener('mousemove', this.handleResizeMoveBound);
        window.addEventListener('mouseup', this.stopColumnResizeBound);
    }

    handleResizeMove(event) {
        if (!this.resizeState) return;
        const { index, startX, widths } = this.resizeState;
        const delta = event.clientX - startX;
        const minimumWidth = 120;
        const resizedWidth = Math.max(minimumWidth, widths[index] + delta);
        const adjacentWidth = Math.max(minimumWidth, widths[index + 1] - (resizedWidth - widths[index]));
        const appliedDelta = widths[index + 1] - adjacentWidth;
        const nextWidths = [...widths];
        nextWidths[index] = widths[index] + appliedDelta;
        nextWidths[index + 1] = adjacentWidth;
        this.columnWidths = nextWidths.map((width) => Math.round(width));
    }

    stopColumnResize() {
        if (this.handleResizeMoveBound) window.removeEventListener('mousemove', this.handleResizeMoveBound);
        if (this.stopColumnResizeBound) window.removeEventListener('mouseup', this.stopColumnResizeBound);
        this.resizeState = undefined;
        this.handleResizeMoveBound = undefined;
        this.stopColumnResizeBound = undefined;
    }

    focusFileInput() {
        if (!this.canUploadToCurrentFolder) {
            this.showToast('Uploads restricted', 'From an Account record, files can only be uploaded to the Account folder.', 'warning');
            return;
        }
        this.files = [];
        this.showUploadModal = true;
        this.shouldFocusModal = true;
    }

    handleSearch(event) {
        this.searchTerm = event.target.value || '';
    }

    handleFilter(event) { this.activeFilter = event.currentTarget.dataset.filter; }
    setListView() { this.viewMode = 'list'; }
    setGridView() { this.viewMode = 'grid'; }

    handleDragOver(event) { event.preventDefault(); event.currentTarget.classList.add('is-dragging'); }
    handleDragLeave(event) { event.currentTarget.classList.remove('is-dragging'); }
    handleDrop(event) {
        event.preventDefault();
        event.currentTarget.classList.remove('is-dragging');
        const droppedFiles = event.dataTransfer?.files;
        if (droppedFiles?.length) this.handleFileChange({ target: { files: droppedFiles, value: null } });
    }

    closeUploadModal() {
        if (this.isUploading) return;
        this.showUploadModal = false;
        // Reset so the next open starts from the drop zone, not an old/failed list.
        this.files = [];
    }
    finishUpload() {
        if (!this.uploadComplete) return;
        this.showUploadModal = false;
        this.files = [];
        const input = this.template.querySelector('.modal-file-input');
        if (input) input.value = null;
    }
    stopModalPropagation(event) { event.stopPropagation(); }
    handleModalBackdropClick() { this.closeUploadModal(); }

    openInSharePoint() {
        const url = this.selectedItemWebUrl || this.currentFolder?.webUrl;
        if (url) {
            window.open(url, '_blank', 'noopener');
        } else {
            this.showToast('SharePoint link unavailable',
                'The selected file or current folder does not have a SharePoint link.', 'warning');
        }
    }

    handleRowSelect(event) {
        this.selectItem(event.currentTarget.dataset);
    }

    handleSelectionChange(event) {
        event.stopPropagation();
        if (event.target.checked) {
            this.addSelectedItem(event.currentTarget.dataset);
        } else {
            this.removeSelectedItem(event.currentTarget.dataset.id);
        }
    }

    stopRowSelection(event) {
        event.stopPropagation();
    }

    selectItem(dataset) {
        const { id, name, url, folder } = dataset;
        this.selectedItemId = id;
        this.selectedItemName = name;
        this.selectedItemWebUrl = url;
        this.selectedItemIsFolder = folder === 'true';
        this.selectedItemIds = [id];
    }

    addSelectedItem(dataset) {
        const { id, name, url, folder } = dataset;
        this.selectedItemId = id;
        this.selectedItemName = name;
        this.selectedItemWebUrl = url;
        this.selectedItemIsFolder = folder === 'true';
        this.selectedItemIds = [...new Set([...this.selectedItemIds, id])];
    }

    removeSelectedItem(id) {
        this.selectedItemIds = this.selectedItemIds.filter((selectedId) => selectedId !== id);
        if (this.selectedItemId === id) {
            const nextId = this.selectedItemIds[this.selectedItemIds.length - 1];
            const nextItem = (this.currentFolder?.children || []).find((item) => item.id === nextId);
            if (nextItem) {
                this.selectedItemId = nextItem.id;
                this.selectedItemName = nextItem.name;
                this.selectedItemWebUrl = nextItem.webUrl;
                this.selectedItemIsFolder = Boolean(nextItem.isFolder);
            } else this.clearSelectedItem();
        }
    }

    clearSelectedItem() {
        this.selectedItemId = undefined;
        this.selectedItemName = undefined;
        this.selectedItemWebUrl = undefined;
        this.selectedItemIsFolder = false;
        this.selectedItemIds = [];
    }

    handleSelectAllFiles(event) {
        const fileIds = (this.currentFolder?.children || []).filter((item) => !item.isFolder).map((item) => item.id);
        if (event.target.checked) {
            this.selectedItemIds = [...new Set([...this.selectedItemIds, ...fileIds])];
            if (!this.selectedItemId && fileIds.length) {
                const firstFile = (this.currentFolder?.children || []).find((item) => item.id === fileIds[0]);
                if (firstFile) {
                    this.selectedItemId = firstFile.id;
                    this.selectedItemName = firstFile.name;
                    this.selectedItemWebUrl = firstFile.webUrl;
                    this.selectedItemIsFolder = false;
                }
            }
        } else {
            this.selectedItemIds = this.selectedItemIds.filter((id) => !fileIds.includes(id));
            if (!this.selectedItemIds.includes(this.selectedItemId)) this.clearSelectedItem();
        }
    }

    async copyLink() {
        const link = this.selectedItemWebUrl || this.currentFolder?.webUrl;
        if (!link) {
            this.showToast('Link unavailable', 'Select a file or load a SharePoint folder first.', 'warning');
            return;
        }
        try {
            await this.copyTextToClipboard(link);
            this.showToast('Link copied', 'The SharePoint link is ready to paste.', 'success');
        } catch (error) {
            this.showToast('Unable to copy link', 'Your browser blocked clipboard access. Copy the link from SharePoint instead.', 'error');
        }
    }

    async copyTextToClipboard(text) {
        // Clipboard API access is commonly denied inside a Salesforce Lightning iframe.
        // Use it first, then fall back to the user-gesture based browser copy command.
        if (navigator.clipboard && window.isSecureContext) {
            try {
                await navigator.clipboard.writeText(text);
                return;
            } catch (error) {
                // Continue to the compatible fallback below.
            }
        }

        const copyField = this.template.querySelector('.clipboard-fallback');
        if (!copyField) throw new Error('Clipboard fallback is unavailable.');
        copyField.value = text;
        copyField.focus();
        copyField.select();
        const copied = document.execCommand('copy');
        copyField.value = '';
        if (!copied) throw new Error('Browser copy command was blocked.');
    }

    async downloadSelectedFile() {
        if (this.downloadDisabled) return;
        try {
            const downloadUrl = await getFileDownloadUrl({ recordId: this.recordId, itemId: this.selectedItemId });
            window.open(downloadUrl, '_blank', 'noopener');
        } catch (error) {
            const message = error?.body?.message || error?.message || 'Unable to download the selected file.';
            this.showToast('Download unavailable', message, 'error');
        }
    }

    // Opens the delete confirmation modal (replaces the old browser window.confirm alert).
    deleteSelectedFiles() {
        const itemIds = this.selectedFileIds;
        if (!itemIds.length || this.isDeleting) return;
        const namesById = new Map((this.currentFolder?.children || []).map((item) => [item.id, item.name]));
        this.pendingDeleteIds = [...itemIds];
        this.pendingDeleteItemNames = itemIds.map((id) => namesById.get(id) || id);
        this.showDeleteModal = true;
        this.shouldFocusModal = true;
    }

    cancelDelete() {
        if (this.isDeleting) return;
        this.showDeleteModal = false;
        this.pendingDeleteIds = [];
        this.pendingDeleteItemNames = [];
    }

    async confirmDelete() {
        const itemIds = this.pendingDeleteIds;
        if (!itemIds.length || this.isDeleting) return;
        // const confirmed = window.confirm(`Delete ${itemIds.length} selected file(s) from SharePoint? This cannot be undone here.`);
        // if (!confirmed) return;
        this.isDeleting = true;
        try {
            await deleteFiles({ recordId: this.recordId, folderItemId: this.currentFolder?.id, itemIds });
            this.clearSelectedItem();
            await this.handleRefresh();
            this.showToast('Files deleted', `${itemIds.length} file(s) deleted from SharePoint.`, 'success');
        } catch (error) {
            const message = error?.body?.message || error?.message || 'Unable to delete the selected files.';
            this.showToast('Delete failed', message, 'error');
        } finally {
            this.isDeleting = false;
            this.cancelDelete();
        }
    }

    exportCurrentTable() {
        const escape = (value) => `"${String(value || '').replace(/"/g, '""')}"`;
        const rows = [
            ['Name', 'File Type', 'Modified', 'Created By', 'SharePoint Link'],
            ...this.libraryRows.map((item) => [item.name, item.fileType, item.modifiedLabel, item.lastModifiedBy, item.webUrl])
        ];
        const csv = rows.map((row) => row.map(escape).join(',')).join('\r\n');
        const file = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(file);
        const anchor = document.createElement('a');
        anchor.href = url;
        anchor.download = 'LinkEase-Files.csv';
        anchor.click();
        URL.revokeObjectURL(url);
    }

    handleFileChange(event) {
        const selectedFiles = Array.from(event.target.files);
        const oversizeFile = selectedFiles.find((file) => file.size > MAX_FILE_SIZE_BYTES);
        if (oversizeFile) {
            this.files = [];
            this.showUploadModal = false;
            event.target.value = null;
            this.showToast('File too large', `${oversizeFile.name} exceeds the 50 MB limit.`, 'error');
            return;
        }
        if (!selectedFiles.length) return;
        // A file whose name already exists in this folder becomes a new SharePoint version.
        const existingNames = new Set((this.currentFolder?.children || [])
            .filter((item) => !item.isFolder)
            .map((item) => (item.name || '').toLowerCase()));
        this.files = selectedFiles.map((file, index) => ({
            id: `${file.name}-${file.lastModified}-${index}`,
            file,
            name: file.name,
            sizeLabel: this.formatFileSize(file.size),
            progress: 0,
            failed: false,
            isNewVersion: existingNames.has((file.name || '').toLowerCase())
        }));
        this.showUploadModal = true;
        this.shouldFocusModal = true;
        // Selecting files starts one multi-file upload session. The Done
        // button appears only after every selected file has finished.
        this.handleUpload();
    }

    updateFileProgress(fileId, progress) {
        this.files = this.files.map((file) => file.id === fileId ? { ...file, progress } : file);
    }

    async handleUpload() {
        if (!this.canUploadToCurrentFolder) {
            this.showToast('Uploads restricted', 'From an Account record, files can only be uploaded to the Account folder.', 'warning');
            return;
        }
        this.isUploading = true;
        let uploadedCount = 0;
        let currentItemId;
        try {
            for (let index = 0; index < this.files.length; index += 1) {
                const item = this.files[index];
                currentItemId = item.id;
                this.uploadStatus = `Uploading ${index + 1} of ${this.files.length}: ${item.name}`;
                this.updateFileProgress(item.id, 1);
                /* Legacy Apex-proxied upload: every byte went browser -> Apex -> SharePoint.
                if (item.file.size <= 2 * 1024 * 1024) {
                    const base64Data = await this.readFileAsBase64(item.file);
                    await uploadFile({
                        recordId: this.recordId,
                        fileName: item.name,
                        base64Data,
                        folderItemId: this.currentFolder?.id
                    });
                } else {
                    const sessionResult = await createUploadSession({
                        recordId: this.recordId,
                        fileName: item.name,
                        folderItemId: this.currentFolder?.id,
                        totalSize: item.file.size
                    });
                    for (const sessionId of sessionResult.sessionIds) {
                        for (let start = 0; start < item.file.size; start += UPLOAD_CHUNK_SIZE) {
                            const chunk = item.file.slice(start, Math.min(start + UPLOAD_CHUNK_SIZE, item.file.size));
                            const base64Data = await this.readBlobAsBase64(chunk);
                            const chunkResult = await uploadChunk({ sessionId, base64Data, start, total: item.file.size });
                            if (!chunkResult?.success) {
                                throw new Error(chunkResult?.errorMessage || 'A SharePoint upload chunk failed. Please retry the file.');
                            }
                            this.updateFileProgress(item.id, Math.min(99, Math.round(((start + chunk.size) / item.file.size) * 100)));
                        }
                    }
                }
                */

                // Direct upload: one Apex call to get pre-authenticated SharePoint
                // upload URL(s), then the browser sends the file straight to SharePoint.
                const sessionResult = await createDirectUploadSessions({
                    recordId: this.recordId,
                    fileName: item.name,
                    folderItemId: this.currentFolder?.id,
                    totalSize: item.file.size
                });
                const uploadUrls = sessionResult?.uploadUrls || [];
                if (!uploadUrls.length) throw new Error('SharePoint did not return an upload URL.');
                // Contract records get two destinations; progress covers all of them.
                const totalBytes = item.file.size * uploadUrls.length;
                for (let urlIndex = 0; urlIndex < uploadUrls.length; urlIndex += 1) {
                    const bytesBefore = item.file.size * urlIndex;
                    await this.uploadFileToSharePoint(uploadUrls[urlIndex], item.file, (bytesSent) => {
                        this.updateFileProgress(item.id, Math.min(99, Math.round(((bytesBefore + bytesSent) / totalBytes) * 100)));
                    });
                }
                this.updateFileProgress(item.id, 100);
                uploadedCount += 1;
            }
            this.showToast('Upload complete', `${uploadedCount} file(s) uploaded to SharePoint.`, 'success');
            await this.handleRefresh();
        } catch (error) {
            const message = error?.body?.message || error?.message || 'An unexpected upload error occurred.';
            if (currentItemId) {
                this.files = this.files.map((file) => file.id === currentItemId ? { ...file, failed: true } : file);
            }
            this.showToast('Upload failed', `${uploadedCount} file(s) uploaded. ${message}`, 'error');
        } finally {
            this.isUploading = false;
            this.uploadStatus = '';
        }
    }

    async loadRootFolder() {
        if (!this.recordId) return;
        this.isLoadingFiles = true;
        this.syncState = 'loading';
        try {
            this.libraryErrorMessage = '';
            const tree = await getFolderTree({ recordId: this.recordId });
            this.rootFolder = tree;
            this.currentFolder = tree;
            this.path = [{ id: tree.id, name: tree.name }];
            this.clearSelectedItem();
            this.isPreparingFolders = false;
            this.folderPreparationAttempts = 0;
            this.hasRequestedFolderReconciliation = false;
            this.clearFolderPreparationRetry();
            if (tree.isFallback) {
                await this.requestFolderReconciliationIfNeeded();
            }
            this.markSynced();
            await notifyRecordUpdateAvailable([{ recordId: this.recordId }]);
        } catch (error) {
            this.rootFolder = null;
            this.currentFolder = null;
            this.path = [];
            const message = error?.body?.message || error?.message || 'Unable to load SharePoint files.';
            if (message.includes('SharePoint folders are being prepared')) {
                this.syncState = 'preparing';
                this.isPreparingFolders = true;
                await this.requestFolderReconciliationIfNeeded();
                this.scheduleFolderPreparationRetry();
            } else {
                this.markSyncFailed(message);
                this.libraryErrorMessage = message;
                this.showToast('Unable to load files', message, 'error');
            }
        } finally {
            this.isLoadingFiles = false;
        }
    }

    async requestFolderReconciliationIfNeeded() {
        if (this.hasRequestedFolderReconciliation || !this.recordId) return;
        this.hasRequestedFolderReconciliation = true;
        try {
            await requestFolderReconciliation({ recordId: this.recordId });
        } catch (error) {
            const message = error?.body?.message || error?.message || 'Unable to request folder preparation.';
            this.showToast('Folder preparation delayed', message, 'warning');
        }
    }

    scheduleFolderPreparationRetry() {
        if (this.folderPreparationTimer || this.folderPreparationAttempts >= MAX_FOLDER_RETRIES) return;
        this.folderPreparationAttempts += 1;
        this.folderPreparationTimer = setTimeout(() => {
            this.folderPreparationTimer = undefined;
            this.loadRootFolder();
        }, FOLDER_RETRY_DELAY_MS);
    }

    clearFolderPreparationRetry() {
        if (this.folderPreparationTimer) clearTimeout(this.folderPreparationTimer);
        this.folderPreparationTimer = undefined;
    }

    async handleRefresh() {
        const current = this.path[this.path.length - 1];
        if (!current || current.id === this.rootFolder?.id) {
            await this.loadRootFolder();
            return;
        }
        await this.openFolder(current.id, current.name, this.path.length - 1);
    }

    markSynced() {
        this.syncState = 'synced';
        this.lastSyncedAt = new Date();
        this.syncErrorMessage = '';
    }

    markSyncFailed(message) {
        this.syncState = 'error';
        this.syncErrorMessage = message;
    }

    /** Header Refresh button: reloads the folder currently on screen. */
    async handleRefreshClick() {
        if (this.isLoadingFiles) return;
        await this.handleRefresh();
    }

    // ----- Preview -----
    handlePreviewClick(event) {
        // Ctrl/Cmd/Shift-click or middle-click keeps the browser's normal
        // "open SharePoint link in a new tab" behaviour.
        if (event.ctrlKey || event.metaKey || event.shiftKey || event.button === 1) {
            event.stopPropagation();
            return;
        }
        event.preventDefault();
        event.stopPropagation();
        const { id, name, url } = event.currentTarget.dataset;
        this.openPreview(id, name, url);
    }

    openPreviewForSelected() {
        if (this.selectedItemIsFolder || !this.selectedItemId) return;
        this.openPreview(this.selectedItemId, this.selectedItemName, this.selectedItemWebUrl);
    }

    openPreview(itemId, itemName, webUrl) {
        if (!itemId) return;
        this.previewFileId = itemId;
        this.previewFileName = itemName || '';
        this.previewFileWebUrl = webUrl;
        this.previewUrl = '';
        this.previewError = '';
        this.showPreviewModal = true;
        this.shouldFocusModal = true;
        this.loadPreview();
    }

    async loadPreview() {
        const itemId = this.previewFileId;
        this.isLoadingPreview = true;
        this.previewError = '';
        try {
            const url = await getFilePreviewUrl({ recordId: this.recordId, itemId });
            if (itemId !== this.previewFileId) return;
            this.isPreviewFrameLoading = true;
            this.previewUrl = url;
        } catch (error) {
            if (itemId === this.previewFileId) {
                this.previewError = error?.body?.message || error?.message || 'Preview is not available for this file.';
            }
        } finally {
            if (itemId === this.previewFileId) this.isLoadingPreview = false;
        }
    }

    reloadPreview() { this.loadPreview(); }

    handlePreviewFrameLoad() { this.isPreviewFrameLoading = false; }

    closePreviewModal() {
        this.showPreviewModal = false;
        this.previewFileId = undefined;
        this.previewFileName = '';
        this.previewFileWebUrl = undefined;
        this.previewUrl = '';
        this.previewError = '';
        this.isLoadingPreview = false;
        this.isPreviewFrameLoading = false;
    }

    openPreviewInSharePoint() {
        if (this.previewFileWebUrl) window.open(this.previewFileWebUrl, '_blank', 'noopener');
        else this.showToast('SharePoint link unavailable', 'This file does not have a SharePoint link.', 'warning');
    }

    async downloadPreviewFile() {
        try {
            const downloadUrl = await getFileDownloadUrl({ recordId: this.recordId, itemId: this.previewFileId });
            if (downloadUrl) window.open(downloadUrl, '_blank', 'noopener');
        } catch (error) {
            const message = error?.body?.message || error?.message || 'Unable to download this file.';
            this.showToast('Download unavailable', message, 'error');
        }
    }

    openVersionsFromPreview() {
        const { previewFileId, previewFileName } = this;
        this.closePreviewModal();
        this.openVersions(previewFileId, previewFileName);
    }

    async handleFolderOpen(event) {
        const { id, name } = event.currentTarget.dataset;
        await this.openFolder(id, name, this.path.length);
    }

    async handleBreadcrumbClick(event) {
        const { id } = event.currentTarget.dataset;
        const prefix = LIBRARY_ROOT.find((crumb) => crumb.id === id);
        if (prefix) {
            await this.loadRootFolder();
            return;
        }
        const index = this.path.findIndex((crumb) => crumb.id === id);
        if (index < 0) return;
        if (index === 0) {
            await this.loadRootFolder();
            return;
        }
        await this.openFolder(id, this.path[index].name, index);
    }

    async openFolder(folderId, folderName, pathIndex) {
        if (!this.recordId || !folderId) return;
        this.isLoadingFiles = true;
        this.syncState = 'loading';
        try {
            this.libraryErrorMessage = '';
            const folder = await getFolderContents({ recordId: this.recordId, folderItemId: folderId });
            folder.name = folder.name || folderName;
            this.currentFolder = folder;
            this.clearSelectedItem();
            const nextPath = this.path.slice(0, pathIndex);
            nextPath.push({ id: folder.id, name: folder.name });
            this.path = nextPath;
            this.markSynced();
        } catch (error) {
            const message = error?.body?.message || error?.message || 'Unable to open this folder.';
            this.markSyncFailed(message);
            this.libraryErrorMessage = message;
            this.showToast('Unable to load files', message, 'error');
        } finally {
            this.isLoadingFiles = false;
        }
    }

    /**
     * Uploads a file directly to a Microsoft Graph upload session URL.
     * The URL is pre-authenticated (like an S3 pre-signed URL), so no
     * Authorization header is sent. Files up to DIRECT_UPLOAD_RANGE_SIZE go
     * in a single PUT; larger files are sent as consecutive byte ranges.
     */
    async uploadFileToSharePoint(uploadUrl, file, onProgress) {
        try {
            for (let start = 0; start < file.size; start += DIRECT_UPLOAD_RANGE_SIZE) {
                const end = Math.min(start + DIRECT_UPLOAD_RANGE_SIZE, file.size);
                await this.putByteRange(uploadUrl, file.slice(start, end), start, end, file.size, onProgress);
            }
        } catch (error) {
            this.cancelUploadSession(uploadUrl);
            throw error;
        }
    }

    putByteRange(uploadUrl, blob, start, end, total, onProgress) {
        return new Promise((resolve, reject) => {
            // XMLHttpRequest (not fetch) so we get upload progress events.
            const request = new XMLHttpRequest();
            request.open('PUT', uploadUrl, true);
            request.setRequestHeader('Content-Type', 'application/octet-stream');
            request.setRequestHeader('Content-Range', `bytes ${start}-${end - 1}/${total}`);
            // Content-Length is set automatically by the browser.
            request.upload.onprogress = (event) => {
                if (event.lengthComputable && onProgress) onProgress(start + event.loaded);
            };
            request.onload = () => {
                // 202 = range accepted, more expected; 200/201 = file complete.
                if (request.status >= 200 && request.status < 300) {
                    if (onProgress) onProgress(end);
                    resolve(request.status);
                } else {
                    reject(new Error(`SharePoint rejected the upload (HTTP ${request.status}). ${this.extractGraphError(request.responseText)}`.trim()));
                }
            };
            request.onerror = () => reject(new Error(
                'Could not reach SharePoint from the browser. Ask your administrator to confirm the SharePoint domain is a CSP Trusted Site (connect-src).'
            ));
            request.ontimeout = () => reject(new Error('The SharePoint upload timed out. Please try again.'));
            request.send(blob);
        });
    }

    /** Best-effort cleanup so a failed upload does not leave an open session in SharePoint. */
    cancelUploadSession(uploadUrl) {
        try {
            const request = new XMLHttpRequest();
            request.open('DELETE', uploadUrl, true);
            request.send();
        } catch (error) {
            // Ignore: SharePoint expires unused upload sessions automatically.
        }
    }

    extractGraphError(responseText) {
        try {
            return JSON.parse(responseText)?.error?.message || '';
        } catch (error) {
            return '';
        }
    }

    readFileAsBase64(file) {
        return this.readBlobAsBase64(file);
    }

    readBlobAsBase64(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = () => resolve(reader.result.split(',')[1]);
            reader.onerror = () => reject(new Error(`Unable to read ${file.name}.`));
            reader.readAsDataURL(file);
        });
    }

    // ----- Version history -----
    handleOpenVersions(event) {
        event.stopPropagation();
        const { id, name } = event.currentTarget.dataset;
        this.openVersions(id, name);
    }

    openVersionsForSelected() {
        if (this.selectedItemIsFolder || !this.selectedItemId) return;
        this.openVersions(this.selectedItemId, this.selectedItemName);
    }

    openVersions(itemId, itemName) {
        if (!itemId) return;
        this.versionsFileId = itemId;
        this.versionsFileName = itemName || '';
        this.versions = [];
        this.versionsError = '';
        this.showVersionsModal = true;
        this.shouldFocusModal = true;
        this.loadVersions();
    }

    reloadVersions() { this.loadVersions(); }

    async loadVersions() {
        const itemId = this.versionsFileId;
        this.isLoadingVersions = true;
        this.versionsError = '';
        try {
            const result = await getFileVersions({ recordId: this.recordId, itemId });
            // Ignore late responses if the user already opened a different file.
            if (itemId === this.versionsFileId) this.versions = result || [];
        } catch (error) {
            if (itemId === this.versionsFileId) {
                this.versionsError = error?.body?.message || error?.message || 'Unable to load versions.';
            }
        } finally {
            if (itemId === this.versionsFileId) this.isLoadingVersions = false;
        }
    }

    closeVersionsModal() {
        this.showVersionsModal = false;
        this.versionsFileId = undefined;
        this.versionsFileName = '';
        this.versions = [];
        this.versionsError = '';
        this.isLoadingVersions = false;
    }

    async downloadVersion(event) {
        const { id, current } = event.currentTarget.dataset;
        const itemId = this.versionsFileId;
        try {
            // The current version is the file itself; older versions use the version endpoint.
            const downloadUrl = current === 'true'
                ? await getFileDownloadUrl({ recordId: this.recordId, itemId })
                : await getFileVersionDownloadUrl({ recordId: this.recordId, itemId, versionId: id });
            if (downloadUrl) window.open(downloadUrl, '_blank', 'noopener');
        } catch (error) {
            const message = error?.body?.message || error?.message || 'Unable to download this version.';
            this.showToast('Download unavailable', message, 'error');
        }
    }

    formatRelativeTime(date) {
        if (!date) return '';
        const minutes = Math.floor((Date.now() - date.getTime()) / 60000);
        if (minutes < 1) return 'just now';
        if (minutes < 60) return `${minutes} min ago`;
        const hours = Math.floor(minutes / 60);
        return `${hours} hr${hours === 1 ? '' : 's'} ago`;
    }

    formatDateTime(value) {
        if (!value) return '';
        const date = new Date(value);
        if (Number.isNaN(date.getTime())) return value;
        return date.toLocaleString(undefined, {
            day: 'numeric', month: 'short', year: 'numeric', hour: 'numeric', minute: '2-digit'
        });
    }

    formatFileSize(bytes) {
        if (!bytes && bytes !== 0) return '';
        return bytes < 1024 * 1024 ? `${Math.ceil(bytes / 1024)} KB` : `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
    }

    formatModified(value) {
        if (!value) return '';
        const modified = new Date(value);
        if (Number.isNaN(modified.getTime())) return value;
        const diffMs = Date.now() - modified.getTime();
        const minutes = Math.floor(diffMs / 60000);
        if (minutes < 1) return 'Just now';
        if (minutes < 60) return `${minutes} minute${minutes === 1 ? '' : 's'} ago`;
        const hours = Math.floor(minutes / 60);
        if (hours < 24) return `${hours} hour${hours === 1 ? '' : 's'} ago`;
        const days = Math.floor(hours / 24);
        if (days < 30) return `${days} day${days === 1 ? '' : 's'} ago`;
        return modified.toLocaleDateString();
    }

    showToast(title, message, variant) {
        this.dispatchEvent(new ShowToastEvent({ title, message, variant }));
    }
}