/* eslint-disable @typescript-eslint/no-explicit-any */

import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/folders";
import "@pnp/sp/files";

export class StaffPostingService {

  private sp: SPFI;

  constructor(sp: SPFI) {
    this.sp = sp;
  }

  /* =========================================================
     1️⃣ Check if NewsType is StaffPosting
  ========================================================== */
  public async isStaffPosting(itemId: number): Promise<boolean> {
    try {

      const item = await this.sp.web.lists
        .getByTitle("CorpCommunication")
        .items
        .getById(itemId)
        .select("Id", "NewsTypes")();

      return item?.NewsType === "StaffPosting";

    } catch (error) {
      console.error("Error checking NewsType:", error);
      return false;
    }
  }


  /* =========================================================
     2️⃣ Fetch Images From TransferListImages Library
        Folder Name = ItemId
  ========================================================== */
  public async getTransferImagesByItemId(itemId: number): Promise<any[]> {
    try {

      const folderName = itemId.toString();

      const folder = this.sp.web.getFolderByServerRelativePath(
        `TransferListImages/${folderName}`
      );

      const files = await folder.files();

      return files || [];

    } catch (error) {
      console.error("Error fetching Transfer images:", error);
      return [];
    }
  }


  /* =========================================================
     3️⃣ Fetch Dropdown Values From TransferSbuIndexList
        Folder Name = ItemId
  ========================================================== */
  public async getTransferSbuIndexesByItemId(itemId: number): Promise<any[]> {
    try {
        const listTitle = "TransferSbuIndexList";
        const folderTitle = itemId.toString();
        
        // 1️⃣ Get real folder path (FileRef) using Title
        const folderItems = await this.sp.web.lists
            .getByTitle(listTitle)
            .items
            .filter(`Title eq '${folderTitle}' and FSObjType eq 1`)
            .select("FileRef")
            ();
        
        if (!folderItems || folderItems.length === 0) {
            console.log("Folder not found");
            return [];
        }
 
        const realFolderPath = folderItems[0].FileRef;
         // 2️⃣ Get items inside that folder using real internal path
        const items = await this.sp.web.lists
            .getByTitle(listTitle)
            .items
            .select("Id", "StartIndex", "SBU/Id", "SBU/TeamName", "FileDirRef")
            .expand("SBU")
            .filter(`startswith(FileDirRef,'${realFolderPath}')`)
            .orderBy("Id", true)();

      return items || [];

    } catch (error) {
      console.error("Error fetching SBU Index list:", error);
      return [];
    }
  }


  /* =========================================================
     4️⃣ Combined Loader (Optional Helper)
  ========================================================== */
  public async loadStaffPostingData(itemId: number): Promise<{
    images: any[];
    sbuOptions: any[];
  }> {

    try {

      const [images, sbuOptions] = await Promise.all([
        this.getTransferImagesByItemId(itemId),
        this.getTransferSbuIndexesByItemId(itemId)
      ]);

      return {
        images,
        sbuOptions
      };

    } catch (error) {
      console.error("Error loading StaffPosting data:", error);
      return {
        images: [],
        sbuOptions: []
      };
    }
  }


}