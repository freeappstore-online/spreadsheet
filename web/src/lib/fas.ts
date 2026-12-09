import { initApp } from "@freeappstore/sdk";

/** Only used for sign-in and the hosted live app access (fas.runtime); the workbook stays in this browser. */
export const fas = initApp({ appId: "spreadsheet" });
