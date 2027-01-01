using System;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace SpamBayes
{
    // Keep both COM event sources alive until the corresponding unsubscribe.
    // Separate connections let automatic delivery handling survive a failure
    // to attach the move event on a particular store.
    internal class FolderEvents
    {
        public virtual Action Moves(Outlook.MAPIFolder folder,
                                    Outlook.MAPIFolderEvents_12_BeforeItemMoveEventHandler handler)
        {
            var source = (Outlook.Folder)folder;
            source.BeforeItemMove += handler;
            return () => source.BeforeItemMove -= handler;
        }

        public virtual Action Arrivals(Outlook.MAPIFolder folder, Outlook.ItemsEvents_ItemAddEventHandler handler)
        {
            var items = folder.Items;
            try { items.ItemAdd += handler; }
            catch { Mail.Release(items); throw; }
            return () =>
            {
                try { items.ItemAdd -= handler; }
                finally { Mail.Release(items); }
            };
        }
    }
}
