import { SPFI } from "@pnp/sp";

export interface ISearchFilters {
  year: number;
  month: string; 
  day: string; 
  dateType: "publish" | "news";
  orgType: "All" | "Corporate" | "SBU";
}

export interface IAttachmentFile {
  FileName: string;
  ServerRelativeUrl: string;
}

export interface INewsCard {
  id: number;
  title: string;
  description: string;
  date: string;
  created: Date;
  img: string;
  likes: number;
  attachments: IAttachmentFile[];
  newsType?: string;
}
interface ICorpCommunicationItem {
  Id: number;
  Title: string;
  MainDescription?: string;
  Created: string;
  Thumbnail?: string;
  LikesCount?: number;
  PublishedDate?: string;
  EventDate?: string;
  AttachmentFiles?: IAttachmentFile[];
  LikedBy?: { Id: number }[];
   // ✅ ADD THIS
  NewsTypes?: {
    WssId?: number;
    TermGuid?: string;
    Label?: string;
  };
}

export class NewsSearchService {
  
  public static async searchNews(
  sp: SPFI,
  filtersInput: ISearchFilters,
  months: string[],
  getTaxonomyLabelByWssId: (wssId: number) => Promise<string>,
  page: number,
  pageSize: number,
  lastId?: number,
  sbuFromUrl?: string | undefined,
): Promise<{ cards: INewsCard[]; likedMap: { [key: number]: boolean }; lastId?: number }>{

    const { year, month, day, dateType, orgType } = filtersInput;

    /* ---------------- CURRENT USER ---------------- */
    const me = await sp.web.currentUser();
    const myId = me.Id;

    /* ---------------- FILTER BUILD ---------------- */
    const filters: string[] = [];
// 1️⃣ Always start with ID (threshold safe)
    filters.push("Created ge datetime'2025-01-01T00:00:00Z' and CommunicationType eq 'News' and Status eq 'Published' ");
    // 2️⃣ FIRST filter by SBU
    // if (sbuFromUrl) {
    //   filters.push(`SBU eq '${sbuFromUrl.trim()}'`);
    // }
       
     if (sbuFromUrl === "HUMAN RESOURCES") {
    } else {
      if (sbuFromUrl) {
        filters.push(`SBU eq '${sbuFromUrl.trim()}'`);
      } 
    } 

   
    
    if (orgType === "All") {
        filters.push(`(PublishIn eq 'Corporate' or PublishIn eq 'SBU')`);
      }

      if (orgType === "Corporate") {
        filters.push(`PublishIn eq 'Corporate'`);
      }

      if (orgType === "SBU") {
        filters.push(`PublishIn eq 'SBU'`);
      }

    // Date column
    const dateColumn = dateType === "publish" ? "PublishedDate" : "EventDate";


  // year range
  if (!month) {
    const yearStart = new Date(year, 0, 1).toISOString();
    const yearEnd = new Date(year + 1, 0, 1).toISOString();

    filters.push(`${dateColumn} ge datetime'${yearStart}' and ${dateColumn} lt datetime'${yearEnd}'`);
  } 
  else {
      const monthIndex = months.indexOf(month);

      // month range
      if (!day) {
        const monthStart = new Date(year, monthIndex, 1).toISOString();
        const monthEnd = new Date(year, monthIndex + 1, 1).toISOString();

        filters.push(`${dateColumn} ge datetime'${monthStart}' and ${dateColumn} lt datetime'${monthEnd}'`);
      } 
      else {
        // exact day
        const dayNum = Number(day);
        const dayStart = new Date(year, monthIndex, dayNum, 0, 0, 0).toISOString();
        const dayEnd = new Date(year, monthIndex, dayNum + 1, 0, 0, 0).toISOString();

        filters.push(`${dateColumn} ge datetime'${dayStart}' and ${dateColumn} lt datetime'${dayEnd}'`);
      }
    }


  const finalFilter = filters.join(" and ");

    /* ---------------- SHAREPOINT QUERY ---------------- */
let filterQuery = finalFilter;

if (lastId) {
  filterQuery += ` and Id lt ${lastId}`;
}

const items: ICorpCommunicationItem[] = await sp.web.lists
  .getByTitle("CorpCommunication")
  .items
  .select(
    "Id",
    "Title",
    "MainDescription",
    "Created",
    "Thumbnail",
    "Attachments",
    "LikesCount",
    "LikedBy/Id",
    "PublishIn",
    "PublishedDate",
    "EventDate",
    "NewsTypes",
    "NewsTypes/Label"
  )
  .expand("AttachmentFiles", "LikedBy")
  .filter(filterQuery)
  .orderBy("Created", false)
  .top(pageSize + 1)();


    /* ---------------- MAP DATA ---------------- */

const likedMap: { [key: number]: boolean } = {};
  
const hasNext = items.length > pageSize;
const trimmedItems = hasNext ? items.slice(0, pageSize) : items;

const mapped: INewsCard[] = await Promise.all(trimmedItems.map(async (item: ICorpCommunicationItem) => {

  let thumbnailUrl = "";

    if (item.AttachmentFiles?.length && item.Thumbnail) {
      const match = item.AttachmentFiles.find((f: IAttachmentFile) =>
        f.FileName.toLowerCase() === item.Thumbnail!.toLowerCase()
      );
      if (match) thumbnailUrl = match.ServerRelativeUrl;
    }

    if (!thumbnailUrl && item.AttachmentFiles?.length) {
      thumbnailUrl = item.AttachmentFiles[0].ServerRelativeUrl;
    }

    if (item.LikedBy?.some((u: { Id: number }) => u.Id === myId)) {
      likedMap[item.Id] = true;
    }

    const displayDate =
      dateType === "publish"
        ? item.PublishedDate
        : item.EventDate;
        // ✅ Resolve correct taxonomy label
         const resolvedLabel = item.NewsTypes?.WssId
            ? await getTaxonomyLabelByWssId(item.NewsTypes.WssId)
            : "";

      return {
        id: item.Id,
        title: item.Title,
        description: item.MainDescription || "",
        created: new Date(item.Created),
        date: displayDate
          ? new Date(displayDate).toLocaleDateString("en-GB", {
              day: "2-digit",
              month: "short",
              year: "numeric"
            })
          : "",
        img: thumbnailUrl || "https://via.placeholder.com/400x250?text=No+Image",
        likes: item.LikesCount || 0,
        attachments: item.AttachmentFiles || [],
        newsType: resolvedLabel,
        newsTypeId: item.NewsTypes?.TermGuid || ""
      };
    })
  );
const newLastId = hasNext ? trimmedItems[trimmedItems.length - 1].Id : undefined;
    return {
      cards: mapped,
      likedMap,
      lastId: newLastId
    };

  }

 }
