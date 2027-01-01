using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace SpamBayes
{
    internal static class FolderSafety
    {
        // Resolve special folders in this store, not the profile's default store.
        // Names and paths can change, including after a settings file was saved.
        private static string DefaultId(Outlook.Store store, Outlook.OlDefaultFolders type)
        {
            Outlook.MAPIFolder folder;
            try { folder = store.GetDefaultFolder(type); }
            catch (COMException ex)
            {
                // A secondary PST may have no Outbox. Other errors are not evidence of absence.
                if (type == Outlook.OlDefaultFolders.olFolderOutbox && ex.ErrorCode == unchecked((int)0x8004010F))
                    return null;
                throw;
            }
            try { return folder == null ? null : folder.EntryID; }
            finally { Mail.Release(folder); }
        }

        public static FolderRef Check(Outlook.MAPIFolder folder, FolderRef expected, Outlook.NameSpace outlook)
        {
            var actual = Mail.Describe(folder);
            if (string.IsNullOrEmpty(actual.StoreId) || string.IsNullOrEmpty(actual.Id) ||
                (expected != null && !actual.SameAs(expected, outlook)))
                throw new InvalidDataException("Outlook returned a different folder. Select the folder again.");

            var properties = folder.PropertyAccessor;
            try
            {
                // PR_FOLDER_TYPE must be FOLDER_GENERIC, never a search folder or root.
                if ((int)(object)properties.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x36010003") != 1)
                    throw new InvalidDataException("Select an ordinary mail folder, outside search folders and the root.");
            }
            finally { Mail.Release(properties); }

            var store = folder.Store;
            Outlook.MAPIFolder root = null;
            Outlook.MAPIFolder ancestor = null;
            try
            {
                string deleted = DefaultId(store, Outlook.OlDefaultFolders.olFolderDeletedItems);
                string outbox = DefaultId(store, Outlook.OlDefaultFolders.olFolderOutbox);
                if (string.IsNullOrEmpty(deleted))
                    throw new InvalidDataException("Cannot identify Deleted Items in this store.");
                root = store.GetRootFolder();
                string rootId = root.EntryID;
                if (FolderRef.SameId(actual.Id, rootId, outlook))
                    throw new InvalidDataException("Select a mail folder below the store root.");
                var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var current = folder;
                while (true)
                {
                    string id = current.EntryID;
                    if (string.IsNullOrEmpty(id) || !visited.Add(id) ||
                        !string.Equals(actual.StoreId, current.StoreID, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("Cannot verify this folder's location.");
                    if (FolderRef.SameId(id, deleted, outlook) || FolderRef.SameId(id, outbox, outlook))
                        throw new InvalidDataException("Choose a folder outside Deleted Items and Outbox.");
                    if (FolderRef.SameId(id, rootId, outlook)) return actual;

                    object parent = current.Parent;
                    Mail.Release(ancestor);
                    current = ancestor = parent as Outlook.MAPIFolder;
                    if (current == null)
                    {
                        Mail.Release(parent);
                        throw new InvalidDataException("Cannot verify this folder's location.");
                    }
                }
            }
            finally { Mail.Release(ancestor); Mail.Release(root); Mail.Release(store); }
        }
    }
}
