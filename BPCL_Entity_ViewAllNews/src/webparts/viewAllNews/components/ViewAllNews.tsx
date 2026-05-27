
import * as React from "react";
import { useState, useEffect } from "react";
import styles from "./ViewAllNews.module.scss";
import type { IViewAllNewsProps } from "./IViewAllNewsProps";
import "bootstrap/dist/css/bootstrap.min.css";
import "@pnp/sp/site-users/web";
import { spfi, SPFI } from "@pnp/sp";
import { SPFx } from "@pnp/sp/behaviors/spfx";
import { NewsSearchService, ISearchFilters } from "./NewsSearchService";
import { Swiper, SwiperSlide } from "swiper/react";
import { Autoplay, Navigation } from "swiper/modules";
import "swiper/css";
import "swiper/css/navigation";
import '@fontsource/inter';             
import '@fontsource/inter/500.css';
import '@fontsource/inter/600.css';
import '@fontsource/inter/700.css';

import { StaffPostingService } from "./StaffPostingService";
import StaffPostingModal from "./StaffPostingModal";

import {
  Row,
  Col,
  Form,
  Button,
  Pagination,
  Carousel,
  Modal,
  Nav,
  Tab,
  Accordion,
  Container,
} from "react-bootstrap";
import "bootstrap-icons/font/bootstrap-icons.css";
// ================= Interfaces =================

interface INewsCard {
    id: number;  
    title: string;
    description: string;
    date: string;
    created: Date; 
    img: string;
    Thumbnail?: string;
  Picture1?: string;
  Picture2?: string;
  Picture3?: string;
  ThumbnailCaption?: string;
  Pic1Caption?: string;
  Pic2Caption?: string;
  Pic3Caption?: string;
    likes: number;
    attachments: IAttachmentFile[];
    newsType?: string;
  }
interface IAttachmentFile {
  FileName: string;
  ServerRelativeUrl: string;
}

type ISPItem = {
  Id: number;
  Title: string;
  MainDescription?: string;
  Created: string;
Thumbnail?: string;
  Picture1?: string;
  Picture2?: string;
  Picture3?: string;
  ThumbnailCaption?: string;
  Pic1Caption?: string;
  Pic2Caption?: string;
  Pic3Caption?: string;
    AttachmentFiles?: IAttachmentFile[];
  MostViewedCount?: number;
  LikesCount?: number;
  LikedBy?: { Id: number }[];
  NewsTypes?: {
    WssId?: number;
    TermGuid?: string;
  };
};


const ViewAllNews: React.FC<IViewAllNewsProps> = (props) => {
 
   /** ---------------- Like State ---------------- */
  const [likedCards, setLikedCards] = useState<{ [key: number]: boolean }>({});

  // ---------------- Pagination State ----------------
  const [currentPage, setCurrentPage] = useState(1);
  const pageSize = 16; // cards per page 
  const [pageLastIds, setPageLastIds] = useState<{ [key: number]: number| undefined }>({});

  const [mostViewedNews, setMostViewedNews] = useState<INewsCard[]>([]);
  const [topNews, setTopNews] = useState<INewsCard[]>([]);

  const [hasSearched, setHasSearched] = useState<boolean>(false);
  const [defaultRecentNews, setDefaultRecentNews] = useState<INewsCard[]>([]); // for reset search

  const [activeTab, setActiveTab] = useState<string>("home");
  const [sbuFromUrl, setSbuFromUrl] = useState<string | undefined>(undefined); // 28Feb

  const [newsCards, setNewsCards] = useState<INewsCard[]>([]);
 


   // ================= Dynamic Year & Month =================
    const currentYear = new Date().getFullYear();

    const years = React.useMemo(() => {
      return [
        currentYear - 1,
        currentYear
      ];
    }, []);

    const months = React.useMemo(() => {
      return [
        "January", "February", "March", "April", "May", "June",
        "July", "August", "September", "October", "November", "December"
      ];
    }, []);

  // ---------------------- Search state ----------------//

const [dateType, setDateType] = useState<"publish" | "news">("publish");
const [selectedYear, setSelectedYear] = useState<number>(currentYear);
const [selectedMonth, setSelectedMonth] = useState<string>("");
const [orgType, setOrgType] = useState<"All" | "Corporate" | "SBU">("All");
const [selectedDay, setSelectedDay] = useState<string>("");

const daysInSelectedMonth = React.useMemo(() => {
  if (!selectedMonth) return [];

  const monthIndex = months.indexOf(selectedMonth);
  const days = new Date(selectedYear, monthIndex + 1, 0).getDate(); // auto leap year logic

  return Array.from({ length: days }, (_, i) => i + 1);
}, [selectedMonth, selectedYear]); 

// const sp: SPFI = React.useMemo(() => {
//     return spfi().using(SPFx(props.context));
//   }, [props.context]);

//const CPH_SITE_URL = "https://bharatpetroleum.sharepoint.com/sites/dev-corporate-publishing-hub";

// Get current site URL
const currentUrl = window.location.href.toLowerCase();

// Decide CPH URL based on environment
let CPH_SITE_URL = ""; 

if (currentUrl.includes("/dev-") || currentUrl.includes("dev-")) {
  CPH_SITE_URL = "https://bharatpetroleum.sharepoint.com/sites/dev-corporate-publishing-hub";
} else if (currentUrl.includes("/qa-") || currentUrl.includes("qa-")) {
  CPH_SITE_URL = "https://bharatpetroleum.sharepoint.com/sites/qa-corporate-publishing-hub";
} else {
  CPH_SITE_URL = "https://bharatpetroleum.sharepoint.com/sites/iconnect-corporate-publishing-hub";
}
 
  const sp: SPFI = React.useMemo(() => {
  return spfi(CPH_SITE_URL) 
    .using(SPFx(props.context));
}, [props.context]);


  /** ---------------- Modal ---------------- */
  const [show, setShow] = useState(false);
  const [selectedItem, setSelectedItem] = useState<INewsCard | null>(null);
  const handleClose = (): void => {
    setShow(false);
    setSelectedItem(null);
  };
  const handleShow = (item: INewsCard): void => {
    setSelectedItem(item);
    setShow(true);
  };

  /** ---------------- Data ---------------- */
 

   const fetchSBUFromTeamMaster = async (): Promise<void> => {
  try {
    // 🔹 Get current site URL (without SitePages)
    const currentSiteUrl = window.location.origin + props.context.pageContext.web.serverRelativeUrl;

    // 🔹 Fetch TeamSiteMaster list
    const items = await sp.web.lists
      .getByTitle("TeamSiteMaster")
      .items
      .select("TeamName", "SiteURL")
      ();

    // 🔹 Match current site URL with SiteURL field
    // const matchedItem = items.find((item: any) =>
      const matchedItem = items.find((item: { SiteURL?: { Url?: string }; TeamName?: string }) =>
      item.SiteURL?.Url?.toLowerCase() === currentSiteUrl.toLowerCase()
    );

    if (matchedItem) {
      setSbuFromUrl(matchedItem.TeamName);
    }
    console.log("TeamName: ",matchedItem.TeamName);

  } catch (error) {
    console.error("Error resolving SBU from TeamSiteMaster", error);
  }
};

const getTaxonomyLabelByWssId = async (wssId: number): Promise<string> => {
  if (!wssId) return "";

  try {
    const items = await sp.web.lists
      .getByTitle("TaxonomyHiddenList")
      .items
      .filter(`ID eq ${wssId}`)
      .select("Id", "Term")();

    return items.length > 0 ? items[0].Term : "";
  } catch (error) {
    console.error("Error resolving taxonomy label:", error);
    return "";
  }
};
  // ================= Fetch from SharePoint ================= 

  const fetchSliderNews = async (): Promise<void> => {

    try {

      const me = await sp.web.currentUser();
      const myId = me.Id;

       const filters: string[] = [
  "Created ge datetime'2024-12-01T00:00:00Z'",
  "CommunicationType eq 'News'",
  "Status eq 'Published'",
]; 

if (sbuFromUrl === "HUMAN RESOURCES") {
  filters.push("(SBU eq 'HRS' or SBU eq 'HRD')");
} else if (sbuFromUrl) {
  filters.push(`SBU eq '${sbuFromUrl.trim()}'`);
}
  
const filterQuery = filters.join(" and ");

      const items: ISPItem[] = await sp.web.lists
        .getByTitle("CorpCommunication")
        .items
        .select(
          "Id",
          "Title",
          "MainDescription",
          "Created",
"Thumbnail",
  "Picture1",
  "Picture2",
  "Picture3",
  "ThumbnailCaption",
  "Pic1Caption",
  "Pic2Caption",
  "Pic3Caption",
            "Attachments",
          "LikesCount",
          "LikedBy/Id",
          "NewsTypes",
          "NewsTypes/TermGuid"
        )
        .expand("AttachmentFiles", "LikedBy")
        // .filter(
        //   sbuFromUrl
        //     ? `Created ge datetime'2024-12-31T00:00:00Z' and SBU eq '${sbuFromUrl}' and CommunicationType eq 'News' and Status eq 'Published'`
        //     : `Created ge datetime'2024-12-31T00:00:00Z' and CommunicationType eq 'News' and Status eq 'Published'`
        // )
              .filter(filterQuery)
        .orderBy("Created", false)
        .top(8)();

      const likedMap: { [key: number]: boolean } = {};

      const mapped: INewsCard[] = await Promise.all(
        items.map(async (item) => {

          let thumbnailUrl = "";

          if (item.AttachmentFiles?.length && item.Thumbnail) {
            const match = item.AttachmentFiles.find((f: IAttachmentFile) =>
                item.Thumbnail && f.FileName.toLowerCase() === item.Thumbnail.toLowerCase()
              );
            if (match) thumbnailUrl = match.ServerRelativeUrl;
          }

          if (!thumbnailUrl && item.AttachmentFiles?.length) {
            thumbnailUrl = item.AttachmentFiles[0].ServerRelativeUrl;
          }

          if (item.LikedBy?.some((u: { Id: number }) => u.Id === myId)) {
            likedMap[item.Id] = true;
          }

         const resolvedLabel = item.NewsTypes?.WssId
                ? await getTaxonomyLabelByWssId(item.NewsTypes.WssId)
                : "";

          return {
            id: item.Id,
            title: item.Title,
            description: item.MainDescription || "",
            created: new Date(item.Created),
            date: new Date(item.Created).toLocaleDateString("en-GB", {
              day: "2-digit",
              month: "short",
              year: "numeric"
            }),
            img: thumbnailUrl || "https://via.placeholder.com/400x250?text=No+Image",
            likes: item.LikesCount || 0,
            attachments: item.AttachmentFiles || [],
            newsType: resolvedLabel,
            newsTypeId: item.NewsTypes?.TermGuid || "",
            Thumbnail: item.Thumbnail,
Picture1: item.Picture1,
Picture2: item.Picture2,
Picture3: item.Picture3,

ThumbnailCaption: item.ThumbnailCaption,
Pic1Caption: item.Pic1Caption,
Pic2Caption: item.Pic2Caption,
Pic3Caption: item.Pic3Caption,
          };
        })
      );

      setTopNews(mapped);
      setLikedCards(likedMap);

    } catch (error) {
      console.error("Slider fetch error", error);
    }
  };

  const fetchRecentNews = async (
    page: number,
    lastId?: number
  ): Promise<void> => {

    try {

      // let filterQuery = `Created ge datetime'2024-12-31T00:00:00Z' and SBU eq '${sbuFromUrl}' and CommunicationType eq 'News' and Status eq 'Published'`;
      

      // if (lastId) {
      //   filterQuery += ` and Id lt ${lastId}`;
      // }
 
       //  Build dynamic filter
    const filters: string[] = [
      "Created ge datetime'2024-12-31T00:00:00Z'",
      "CommunicationType eq 'News'",
      "Status eq 'Published'",
    ];

    if (sbuFromUrl === "HUMAN RESOURCES") {
      filters.push("(SBU eq 'HRS' or SBU eq 'HRD')");
    } else if (sbuFromUrl) {
      filters.push(`SBU eq '${sbuFromUrl.trim()}'`);
    }

    if (lastId) {
      filters.push(`Id lt ${lastId}`);
    }

    const filterQuery = filters.join(" and ");

      const items: ISPItem[]= await sp.web.lists
        .getByTitle("CorpCommunication")
        .items
        .select(
          "Id",
          "Title",
          "MainDescription",
          "Created",
"Thumbnail",
  "Picture1",
  "Picture2",
  "Picture3",
  "ThumbnailCaption",
  "Pic1Caption",
  "Pic2Caption",
  "Pic3Caption",
            "Attachments",
          "LikesCount",
          "LikedBy/Id",
          "NewsTypes",
          "NewsTypes/TermGuid"
        )
        .expand("AttachmentFiles", "LikedBy")
        .filter(filterQuery)
        .orderBy("Id", false)
        .top(pageSize)();

      const mapped: INewsCard[] = await Promise.all(
        items.map(async (item) => {

          let thumbnailUrl = "";

          if (item.AttachmentFiles?.length && item.Thumbnail) {
            const match = item.AttachmentFiles.find((f: IAttachmentFile) =>
              item.Thumbnail && f.FileName.toLowerCase() === item.Thumbnail.toLowerCase()
            );
            if (match) thumbnailUrl = match.ServerRelativeUrl;
          }

          if (!thumbnailUrl && item.AttachmentFiles?.length) {
            thumbnailUrl = item.AttachmentFiles[0].ServerRelativeUrl;
          }

        const resolvedLabel = item.NewsTypes?.WssId
                  ? await getTaxonomyLabelByWssId(item.NewsTypes.WssId)
                  : "";

          return {
            id: item.Id,
            title: item.Title,
            description: item.MainDescription || "",
            created: new Date(item.Created),
            date: new Date(item.Created).toLocaleDateString("en-GB", {
              day: "2-digit",
              month: "short",
              year: "numeric"
            }),
            img: thumbnailUrl || "https://via.placeholder.com/400x250?text=No+Image",
            likes: item.LikesCount || 0,
            attachments: item.AttachmentFiles || [],
            newsType: resolvedLabel,
            Thumbnail: item.Thumbnail,
Picture1: item.Picture1,
Picture2: item.Picture2,
Picture3: item.Picture3,

ThumbnailCaption: item.ThumbnailCaption,
Pic1Caption: item.Pic1Caption,
Pic2Caption: item.Pic2Caption,
Pic3Caption: item.Pic3Caption,
          };
        })
      );

      if (page === 1) {
        setDefaultRecentNews(mapped);
      }

      setNewsCards(mapped);

     // const newLastId = items.length ? items[items.length - 1].Id : undefined; latest change on 17 march
      //  setPageLastIds(prev => ({
      //   ...prev,
      //   [page]: newLastId ?? undefined
      // }));

     const newLastId =
      items.length === pageSize
        ? items[items.length - 1].Id
        : undefined;

      setPageLastIds(prev => ({
      ...prev,
      [page]: newLastId
    }));

    

    } catch (error) {
      console.error("Recent news fetch error", error);
    }
  };

  // slice data for current page
    const goToPage = async (page: number): Promise<void> => {
    if (page < 1) return;
    setCurrentPage(page);
    if (hasSearched) {

      const filters: ISearchFilters = {
        year: selectedYear,
        month: selectedMonth,
        day: selectedDay,
        dateType: dateType,
        orgType: orgType
      };

      let lastIdForPage: number | undefined = undefined;

        if (page > 1) {
          lastIdForPage = pageLastIds[page - 1];
        }

        const result = await NewsSearchService.searchNews(
          sp,
          filters,
          months,
          getTaxonomyLabelByWssId,
          page,
          pageSize,
          lastIdForPage,
           sbuFromUrl
        );

        setNewsCards(result.cards);
        setLikedCards(result.likedMap);
        setPageLastIds(prev => ({
          ...prev,
          [page]: result.lastId ?? undefined
        }));

    } else {

      let lastIdForPage: number | undefined = undefined;

      if (page > 1) {
        lastIdForPage = pageLastIds[page - 1];
      }

      await fetchRecentNews(page, lastIdForPage);
    }
  };

  const staffPostingService = React.useMemo(() => {
      return new StaffPostingService(sp);
    }, [sp]);

  const addUserToLikedByREST = async (itemId: number):Promise<void> => {
    try {
    // const webUrl = props.context.pageContext.web.absoluteUrl;
      const webUrl =  CPH_SITE_URL;

      /* ---------------- 1. DIGEST ---------------- */
      const digestRes = await fetch(`${webUrl}/_api/contextinfo`, {
        method: "POST",
        headers: { "Accept": "application/json;odata=verbose" }
      });
      const digestJson = await digestRes.json();
      const digest = digestJson.d.GetContextWebInformation.FormDigestValue;

      /* ---------------- 2. CURRENT USER ---------------- */
      const meRes = await fetch(`${webUrl}/_api/web/currentuser`, {
        headers: { "Accept": "application/json;odata=verbose" }
      });
      const meJson = await meRes.json();
      const meId = meJson.d.Id;

      /* ---------------- 3. ITEM DATA ---------------- */
      const itemRes = await fetch(
        `${webUrl}/_api/web/lists/getbytitle('CorpCommunication')/items(${itemId})?$select=Id,LikesCount,LikedBy/Id&$expand=LikedBy`,
        { headers: { "Accept": "application/json;odata=verbose" } }
      );
      const itemJson = await itemRes.json();

      const existingUsers: number[] = itemJson.d.LikedBy?.results
        ? itemJson.d.LikedBy.results.map((u: { Id: number }) => Number(u.Id))
        : [];

      const alreadyLiked = existingUsers.indexOf(meId) !== -1;

      let updatedUsers: number[] = [];
      let updatedLikeCount = itemJson.d.LikesCount  || 0;

      /* ---------------- 4. TOGGLE LOGIC ---------------- */
      if (alreadyLiked) {
        // 🔻 UNLIKE
        updatedUsers = existingUsers.filter(id => id !== meId);
        updatedLikeCount = Math.max(0, updatedLikeCount - 1);
      } else {
        // ❤️ LIKE
        updatedUsers = [...existingUsers, meId];
        updatedLikeCount = updatedLikeCount + 1;
      }

      /* ---------------- 5. PAYLOAD ---------------- */
      const payload = {
        "__metadata": {
          "type": "SP.Data.CorpCommunicationListItem"
        },
        "LikedById": {
          "results": updatedUsers
        },
        "LikesCount": updatedLikeCount
      };

      /* ---------------- 6. UPDATE ---------------- */
      const updateUrl = `${webUrl}/_api/web/lists/getbytitle('CorpCommunication')/items(${itemId})`;

      const res = await fetch(updateUrl, {
        method: "POST",
        headers: {
          "Accept": "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
          "X-RequestDigest": digest,
          "IF-MATCH": "*",
          "X-HTTP-Method": "MERGE"
        },
        body: JSON.stringify(payload)
      });

      if (!res.ok) {
        const errText = await res.text();
        console.error("REST Update Failed:", errText);
        throw new Error("REST update failed");
      }

      /* ---------------- 7. UI STATE UPDATE ---------------- */

      // update liked state
      setLikedCards(prev => ({
        ...prev,
        [itemId]: !alreadyLiked
      }));

      // update count in UI instantly
      setNewsCards(prev =>
        prev.map(card =>
          card.id === itemId
            ? { ...card, likes: updatedLikeCount }
            : card
        )
      );
      // update count in UI instantly in Top Carousel
          setTopNews(prev =>
            prev.map(card =>
              card.id === itemId
                ? { ...card, likes: updatedLikeCount }
                : card
            )
          );

      console.log(alreadyLiked ? "Unliked ❌" : "Liked ❤️");

    } catch (err) {
      console.error("Toggle Like Error ", err);
    }
};
 
const incrementMostViewedCount = async (itemId: number) : Promise<void> => {
  try {
  //  const webUrl = props.context.pageContext.web.absoluteUrl;
      const webUrl = CPH_SITE_URL;

    /* ----------- 1. DIGEST ----------- */
    const digestRes = await fetch(`${webUrl}/_api/contextinfo`, {
      method: "POST",
      headers: { "Accept": "application/json;odata=verbose" }
    });
    const digestJson = await digestRes.json();
    const digest = digestJson.d.GetContextWebInformation.FormDigestValue;

    /* ----------- 2. GET CURRENT COUNT ----------- */
    const itemRes = await fetch(
      `${webUrl}/_api/web/lists/getbytitle('CorpCommunication')/items(${itemId})?$select=Id,MostViewedCount`,
      { headers: { "Accept": "application/json;odata=verbose" } }
    );
    const itemJson = await itemRes.json();

    const currentCount = itemJson.d.MostViewedCount || 0;
    const updatedCount = currentCount + 1;

    /* ----------- 3. UPDATE ----------- */
    const payload = {
      "__metadata": {
        "type": "SP.Data.CorpCommunicationListItem"
      },
      "MostViewedCount": updatedCount
    };

    const updateUrl = `${webUrl}/_api/web/lists/getbytitle('CorpCommunication')/items(${itemId})`;

    const res = await fetch(updateUrl, {
      method: "POST",
      headers: {
        "Accept": "application/json;odata=verbose",
        "Content-Type": "application/json;odata=verbose",
        "X-RequestDigest": digest,
        "IF-MATCH": "*",
        "X-HTTP-Method": "MERGE"
      },
      body: JSON.stringify(payload)
    });

    if (!res.ok) {
      const errText = await res.text();
      console.error("MostViewed update failed:", errText);
    }

  } catch (err) {
    console.error("MostViewed increment error ❌", err);
  }
};

const fetchMostViewedNews = async (): Promise<INewsCard[]> => {

  //  Build dynamic filter
  const filters: string[] = [
    "Created ge datetime'2024-12-31T00:00:00Z'",
    "CommunicationType eq 'News'",
    "Status eq 'Published'",
  ];

  if (sbuFromUrl === "HUMAN RESOURCES") {
    filters.push("(SBU eq 'HRS' or SBU eq 'HRD')");
  } else if (sbuFromUrl) {
    filters.push(`SBU eq '${sbuFromUrl.trim()}'`);
  }

  const filterQuery = filters.join(" and ");

  const items: ISPItem[] = await sp.web.lists
    .getByTitle("CorpCommunication")
    .items
    .select(
      "Id",
      "Title",
      "MainDescription",
      "Created",
"Thumbnail",
  "Picture1",
  "Picture2",
  "Picture3",
  "ThumbnailCaption",
  "Pic1Caption",
  "Pic2Caption",
  "Pic3Caption",
        "Attachments",
      "MostViewedCount",
      "NewsTypes",
      "NewsTypes/Label",
      "NewsTypes/TermGuid"
    )
    .expand("AttachmentFiles")
        .filter(filterQuery) 
    // .filter( `Created ge datetime'2024-12-31T00:00:00Z' and SBU eq '${sbuFromUrl}' and CommunicationType eq 'News' and Status eq 'Published'`)
    .orderBy("MostViewedCount", false)
    .top(20)();

  return Promise.all(
    items.map(async (item) => {

      let thumbnailUrl = "";

      if (item.AttachmentFiles?.length && item.Thumbnail) {
        const match = item.AttachmentFiles.find((f: IAttachmentFile) =>
                item.Thumbnail && f.FileName.toLowerCase() === item.Thumbnail.toLowerCase()
              );
        if (match) thumbnailUrl = match.ServerRelativeUrl;
      }

      if (!thumbnailUrl && item.AttachmentFiles?.length) {
        thumbnailUrl = item.AttachmentFiles[0].ServerRelativeUrl;
      }

      //  Resolve taxonomy label metadata 
      const resolvedLabel = item.NewsTypes?.WssId
                ? await getTaxonomyLabelByWssId(item.NewsTypes.WssId)
                : "";

      return {
        id: item.Id,
        title: item.Title,
        description: item.MainDescription || "",
        created: new Date(item.Created),
        date: new Date(item.Created).toLocaleDateString("en-GB", {
          day: "2-digit",
          month: "short",
          year: "numeric"
        }),
        img: thumbnailUrl || "https://via.placeholder.com/400x250?text=No+Image",
        likes: 0,
        attachments: item.AttachmentFiles || [],
        newsType: resolvedLabel,   //  ADD THIS
        newsTypeId: item.NewsTypes?.TermGuid || "",
        Thumbnail: item.Thumbnail,
Picture1: item.Picture1,
Picture2: item.Picture2,
Picture3: item.Picture3,

ThumbnailCaption: item.ThumbnailCaption,
Pic1Caption: item.Pic1Caption,
Pic2Caption: item.Pic2Caption,
Pic3Caption: item.Pic3Caption,
      };
    })
  );
};

const handleSearch = async (e: React.FormEvent):Promise<void> => {
  e.preventDefault();

  const filters: ISearchFilters = {
    year: selectedYear,
    month: selectedMonth, 
    day: selectedDay,          // "" = All
    dateType: dateType,            // "publish" | "news"
    orgType: orgType               // "All" | "Corporate" | "SBU"
  };

 const result = await NewsSearchService.searchNews(
      sp,
      filters,
      months,
      getTaxonomyLabelByWssId, 
      1,
      pageSize,
      undefined,
      sbuFromUrl,
    );

    setNewsCards(result.cards);
    setLikedCards(result.likedMap);

    setPageLastIds({
      1: result.lastId ?? undefined
    });
      setCurrentPage(1); // reset pagination
      setHasSearched(true);
      setActiveTab("home");
};


const handleReset = async (): Promise<void> => {
  // reset filters
  setDateType("publish");
  setSelectedYear(currentYear);
  setSelectedMonth("");
  setSelectedDay("");
  setOrgType("All");
 
  // reset recent news
  setNewsCards(defaultRecentNews);

  // reset pagination cursor
  setPageLastIds({});

  // reset UI states
  setCurrentPage(1);
  setHasSearched(false);
  setActiveTab("home");

  // reload first page correctly
  await fetchRecentNews(1, undefined);
};


useEffect(() => {
  const init = async (): Promise<void> => {
      await fetchSBUFromTeamMaster();
      };
      init().catch(console.error);
    }, []);

useEffect(() => {
  if (!sbuFromUrl) return;

  const loadData = async (): Promise<void> => {
    try {
      await fetchSliderNews().catch(console.error);
      await fetchRecentNews(1, undefined).catch(console.error);

      const data = await fetchMostViewedNews();
      setMostViewedNews(data);

    } catch (error) {
      console.error(error);
    }
  };
  loadData().catch(console.error);
}, [sbuFromUrl]);

const getCaption = (fileName: string) => {
  if (!selectedItem) return "";

  if (fileName === selectedItem.Thumbnail) return selectedItem.ThumbnailCaption;
  if (fileName === selectedItem.Picture1) return selectedItem.Pic1Caption;
  if (fileName === selectedItem.Picture2) return selectedItem.Pic2Caption;
  if (fileName === selectedItem.Picture3) return selectedItem.Pic3Caption;

  return "";
};

  return (
    <section className={`${styles.viewAllNews}`}>
        {/* ---------- Swiper Slider ---------- */}
            <Container fluid className={styles.swiperSection}>
            <h5 className="text-white mb-3 mt-4 mx-5">Corporate News</h5>
 
        <div className={styles.sliderRow}>
            <button className={styles.prevBtn}>
              <i className="bi bi-chevron-left"/>
            </button>
            <Swiper
    modules={[Autoplay, Navigation]}
    spaceBetween={20}
    slidesPerView={4}
    loop={newsCards.length > 4}
    navigation={{
      prevEl: `.${styles.prevBtn}`,
      nextEl: `.${styles.nextBtn}`,
    }}
    autoplay={{ delay: 2500, disableOnInteraction: false }}
    breakpoints={{
      0: { slidesPerView: 1 },
      576: { slidesPerView: 2 },
      768: { slidesPerView: 3 },
      1200: { slidesPerView: 4 },
    }}
  >
    {topNews.slice(0, 8).map((card) => (
  <SwiperSlide key={card.id}>
    <div
      className={`card ${styles.newsCard}`}
      style={{ cursor: "pointer" }}
      onClick={async () => {
        await incrementMostViewedCount(card.id);
        handleShow(card);
      }}
    >
      <div className={styles.imageWrapper}>
        <img
          src={card.img}
          alt={card.title}
          className={styles.cardImage}
        />

        <button
          className={`${styles.likeButton} ${
            likedCards[card.id] ? styles.liked : ""
          }`}
          onClick={async (e) => {
            e.stopPropagation();
            await addUserToLikedByREST(card.id);
          }}
        >
          <i className="bi bi-hand-thumbs-up-fill" />
          {card.likes}
        </button>
      </div>

      <div className={styles.cardContent}>
        <h6 className={styles.cardTitle} title={card.title}>
          {card.title}
        </h6>
        <span>{card.date}</span>
      </div>
    </div>
  </SwiperSlide>
))}
  </Swiper>
  <button className={styles.nextBtn}>
    <i className="bi bi-chevron-right"/>
  </button>
  </div>
            </Container>
        
        {/* ---------- End Swiper Slider ---------- */}

        {/* ---------- Search Accordion (UI PRESERVED) ---------- */}
        <div className="p-md-5 p-3">
          <Accordion className="mb-3" >
              <Accordion.Item eventKey="0">
                <Accordion.Header>Search by</Accordion.Header>
                <Accordion.Body>
                    <Form onSubmit={handleSearch}>

                      <Row className="g-3">
                        <Col xs={12} className="mt-3">
                          <div className="d-flex justify-content-center gap-4">
                          <Form.Check
                            type="radio"
                            name="dateType"
                            label="Date of Publishing"
                            id="datePublishing"
                            checked={dateType === "publish"}
                            onChange={() => setDateType("publish")}
                          />
                          <Form.Check
                            type="radio"
                            name="dateType"
                            label="Date of News"
                            id="dateEvent"
                            checked={dateType === "news"}
                            onChange={() => setDateType("news")}
                          />
                        </div>
                      </Col>

                      {/* Year / Month / Category */}
                      <Col xs={12}>
                    <div className="d-flex justify-content-center gap-3">
                            <Form.Select className="w-auto"
                              value={selectedYear}
                              onChange={(e) => setSelectedYear(Number(e.target.value))}
                            >
                              {years.map((y) => (
                                <option key={y} value={y}>{y}</option>
                              ))}
                            </Form.Select>
                        
                            <Form.Select className="w-auto"
                              value={selectedMonth}
                              onChange={(e) => setSelectedMonth(e.target.value)}
                            >
                              <option value="">All</option>
                              {months.map((m) => (
                                <option key={m} value={m}>{m}</option>
                              ))}
                            </Form.Select>
                        
                          <Form.Select className="w-auto"
                              value={selectedDay}
                              onChange={(e) => setSelectedDay(e.target.value)}
                              disabled={!selectedMonth}   // disabled until month selected
                            >
                              <option value="">All</option>

                              {daysInSelectedMonth.map((day) => (
                                <option key={day} value={day.toString()}>
                                  {day}
                                </option>
                              ))}
                            </Form.Select>
                          </div>
                        </Col>
                      <Col xs={12}>
                        <div className="d-flex justify-content-center gap-4">
                          <Form.Check
                            type="radio"
                            name="orgType"
                            label="ALL"
                            id="orgAll"
                            checked={orgType === "All"}
                            onChange={() => setOrgType("All")}
                          />
                          <Form.Check
                            type="radio"
                            name="orgType"
                            label="CORPORATE"
                            id="orgCorp"
                            checked={orgType === "Corporate"}
                            onChange={() => setOrgType("Corporate")}
                          />
                          <Form.Check
                            type="radio"
                            name="orgType"
                            label="SBU"
                            id="orgSBU"
                            checked={orgType === "SBU"}
                            onChange={() => setOrgType("SBU")}
                          />
                        </div>
                      </Col>
                      <Col xs={12}>
                        <div className="d-flex justify-content-center gap-3">
                          {/* Search Button */}
                          <Button className={styles.primaryBtn} type="submit">
                            Search
                          </Button>

                          <Button
                              className={styles.primaryOutlineBtn}
                              type="button"
                              onClick={handleReset}
                            >
                              Reset
                          </Button>
                        </div>
                      </Col>
                    </Row>
                    </Form>
                </Accordion.Body>
              </Accordion.Item>
          </Accordion>

        {/* ---------- Tabs (UI PRESERVED) ---------- */}
          <Tab.Container activeKey={activeTab} onSelect={(k) => setActiveTab(k || "home")}>

          <Nav variant="tabs">
            <Nav.Item>
              <Nav.Link eventKey="home">Recent News</Nav.Link>
            </Nav.Item>
            <Nav.Item>
              <Nav.Link eventKey="option2">Most Viewed</Nav.Link>
            </Nav.Item>
          </Nav>

          <Tab.Content className="mt-3">

            {/* ================= Recent News Tab ================= */}
            <Tab.Pane eventKey="home">
              {hasSearched && newsCards.length === 0 && (
                  <div className="text-center mt-4 mb-4">
                    <h6>No records found for selected filter</h6>
                  </div>
                )}

              <div className="row">
                {/* {paginatedRecentNews.map((card) => ( */}
                  {newsCards.map((card) => (
                  <div
                    key={card.id}
                    className="col-lg-3 col-md-6 col-sm-12 mb-4 d-flex"
                  >
                    <div
                      className={`card h-100 ${styles.newsCard}`}
                      onClick={async () => {
                        await incrementMostViewedCount(card.id);
                        handleShow(card);
                      }}
                      style={{ cursor: "pointer" }}
                    >
                      <div className={styles.imageWrapper}>
                        <img
                          src={card.img}
                          alt={`News ${card.id}`}
                          className={styles.cardImage}
                        />

                        <button
                          className={`${styles.likeButton} ${likedCards[card.id] ? styles.liked : ""}`}
                          onClick={async(e) => {
                            e.stopPropagation();
                            // toggleLike(card.id);
                            await addUserToLikedByREST(card.id); 
                          }}
                        >
                          <i className="bi bi-hand-thumbs-up-fill"/>
                          {card.likes}
                        </button>
                          </div>
    
                        <div className={styles.cardContent}>
                            <h6 className={styles.cardTitle} title={card.title}>
                              {card.title}
                            </h6>
                            <span>{card.date}</span>
                          </div>
                      
                    </div>
                  </div>
                ))}
              </div>

              {/* ---------- Pagination (ONLY Recent News) ---------- */}
            {newsCards.length > 0 && (
                <div className={styles.tableFooter}>
                  <div className={styles.entriesInfo}>
                    Showing {(currentPage - 1) * pageSize + 1} -
                    {(currentPage - 1) * pageSize + newsCards.length}
                  </div>
                  <Pagination size="sm" className={styles.customPagination}>
                        <Pagination.Prev
                          disabled={currentPage === 1}
                          onClick={() => goToPage(currentPage - 1)}
                        />
                        {/* Previous Page */}
                        {currentPage > 1 && (
                          <Pagination.Item onClick={() => goToPage(currentPage - 1)}>
                            {currentPage - 1}
                          </Pagination.Item>
                        )}
                        {/* Current Page */}
                        <Pagination.Item active>
                          {currentPage}
                        </Pagination.Item>

                        {/* Next Page */}
                        {pageLastIds[currentPage] && (
                          <Pagination.Item onClick={() => goToPage(currentPage + 1)}>
                            {currentPage + 1}
                          </Pagination.Item>
                        )}
                        <Pagination.Next
                          disabled={!pageLastIds[currentPage]}
                          onClick={() => goToPage(currentPage + 1)}
                        />
                      </Pagination>
                  {/* <Pagination size="sm" className={styles.customPagination}>
                    <Pagination.Prev
                      disabled={currentPage === 1}
                      onClick={() => goToPage(currentPage - 1)}
                    />
                    <Pagination.Item active>
                      {currentPage}
                    </Pagination.Item>

                   <Pagination.Next
                      disabled={!pageLastIds[currentPage]}
                      onClick={() => goToPage(currentPage + 1)}
                    />
                  </Pagination> */}

                </div>
              )}
             
            </Tab.Pane>

            {/* ================= Most Viewed Tab ================= */}
            <Tab.Pane eventKey="option2">
              <div className="row">
                {mostViewedNews.map((card) => (
                  <div
                    key={card.id}
                    className="col-lg-3 col-md-6 col-sm-12 mb-4 d-flex"
                  >
                    <div
                      className={`card h-100 ${styles.newsCard}`}
                      onClick={async () => {
                        await incrementMostViewedCount(card.id);
                        handleShow(card);
                      }}
                      style={{ cursor: "pointer" }}
                    >
                      <div className={styles.imageWrapper}>
                        <img
                          src={card.img}
                          alt={`News ${card.id}`}
                          className={styles.cardImage}
                        />
                      </div>
                        <div className={styles.cardContent}>
                            <h6 className={styles.cardTitle} title={card.title}>
                              {card.title}
                            </h6>
                            <span>{card.date}</span>
                          </div>

                        {/* <div className={styles.cardOverlay}>
                          <h6 className={styles.cardTitle} title={card.title}>
                            {card.title}
                          </h6>
                          <p className={styles.cardDate}>{card.date}</p>
                        </div> */}
                      
                    </div>
                  </div>
                ))}
              </div>
            </Tab.Pane>

          </Tab.Content>
        </Tab.Container>
      </div> 
     
     {/* ---------- Modal ---------- */}
      {selectedItem && selectedItem.newsType === "Staff Posting" ? (
          <StaffPostingModal
            show={show}
            onClose={handleClose}
            itemId={selectedItem.id}
            title={selectedItem.title}
            date={selectedItem.date}
            service={staffPostingService}
          />
    ) : (
          <Modal show={show} onHide={handleClose} size="lg" centered style={{ zIndex: 9999 }}>
            {selectedItem && (
                <>
              <Modal.Header closeButton>
                <Modal.Title className={styles.pageModalTitle}>{selectedItem.title}</Modal.Title>
                </Modal.Header>

                <Modal.Body className="p-3">
                  <Carousel  className={styles.modalCarousel}                
                      interval={3000} // auto-slide every 3 seconds
                      controls={true} // show arrows
                      indicators={false} // show dots
                      pause="hover"
                      nextIcon={
                        <span
                          aria-hidden="true"
                          className="carousel-control-next-icon"
                          style={{ filter: "invert(1)" }}
                        />
                      }
                      prevIcon={
                        <span
                          aria-hidden="true"
                          className="carousel-control-prev-icon"
                          style={{ filter: "invert(1)" }}
                        />
                      } 
                      // className={styles.popupCarousel}
                    >
                    
                    {/* {selectedItem.attachments.map((img, i) => (
                      <Carousel.Item key={i}>
                        <img
                          src={`${window.location.origin}${img.ServerRelativeUrl}`}
                          loading="lazy"
                        />
                      </Carousel.Item>
                    ))} */}
                    {selectedItem.attachments.map((img, i) => {
  const caption = getCaption(img.FileName);

  return (
    <Carousel.Item key={i}>
      <div style={{ position: "relative" }}>
        <img
          src={`${window.location.origin}${img.ServerRelativeUrl}`}
          loading="lazy"
          style={{
            width: "100%",
            height: "400px",
            objectFit: "cover",
          }}
        />

        {/*  Caption + Line */}
        {caption && (
          <div
            style={{
              position: "absolute",
              bottom: "14px",
              left: "50%",
              transform: "translateX(-50%)",
              textAlign: "center",
              color: "#fff",
              textShadow: "0 1px 4px rgba(0,0,0,0.9)",
               background: "rgba(0, 0, 0, 0.55)",
                  padding: "10px 15px",
            }} 
          >
            <div
              style={{
                fontSize: "15px",
                fontWeight: 600,
                
              }}
            >
              {caption}
            </div>

            {/* <div
              style={{
                margin: "4px auto 0",
                width: "120px",
                height: "2px",
                background: "#fff",
                borderRadius: "2px",
              }}
            /> */} 
          </div>
        )}
      </div>
    </Carousel.Item>
  ); 
})} 
                  </Carousel>

                  <div className="p-1">
                    <p className={`${styles.date} mb-2`}>{selectedItem.date}</p>
                    <div
                        className={`${styles.previewDesc} mb-2`}
                        dangerouslySetInnerHTML={{ __html: selectedItem.description }}
                      />
                  </div>
                
            </Modal.Body>
        </>
          )}
      </Modal>
  )}
  
    </section>
  );
};

export default ViewAllNews;
