import { IPersonaProps } from "@fluentui/react";
import { SPCrudOperations } from "./SPCrudOperations";
import { SPHttpClient } from '@microsoft/sp-http';

export class SPHelpers {
  private padWithZero(num: number): string {
    return num < 10 ? `0${num}` : `${num}`;
  }

  public convertGMTToLocalTime24Hour(gmtDate: string): string {
    // Create a Date object from the GMT date string
    const date = new Date(gmtDate); // JavaScript Date will automatically interpret the GMT date
    // Extract hours, minutes, and seconds in the local time zone
    const hours = date.getHours();
    const minutes = date.getMinutes();
    const seconds = date.getSeconds();
    // Format the time as HH:mm:ss
    const formattedTime = `${this.padWithZero(hours)}:${this.padWithZero(
      minutes
    )}:${this.padWithZero(seconds)}`;
    return formattedTime;
  }

  public convertGMTToLocalTime12Hour(gmtDate: string): string {
    // Create a Date object from the GMT date string
    const date = new Date(gmtDate);
    // Extract hours, minutes, and seconds in the local time zone
    let hours = date.getHours();
    const minutes = date.getMinutes();
    const seconds = date.getSeconds();
    // Determine AM or PM
    const ampm = hours >= 12 ? "PM" : "AM";
    // Convert to 12-hour format
    hours = hours % 12;
    if (hours === 0) {
      hours = 12; // Handle the case where 0 hours is 12 in 12-hour format
    }
    // Format the time as hh:mm:ss AM/PM
    const formattedTime = `${this.padWithZero(hours)}:${this.padWithZero(
      minutes
    )}:${this.padWithZero(seconds)} ${ampm}`;

    return formattedTime;
  }

  public convertLocalToGMT(localDate: Date): Date {
    // Get the time in milliseconds since January 1, 1970, 00:00:00 UTC
    const utcMilliseconds =
      localDate.getTime() - localDate.getTimezoneOffset() * 60000;

    // Create a new Date object using the UTC milliseconds
    const gmtDate = new Date(utcMilliseconds);

    return gmtDate;
  }

  public setDateWithSelectedTime(date: Date | undefined, timeString: string): Date {
    // Split the time string into hours and minutes
    const [hours, minutes] = timeString.split(":").map(Number);

    // Set the hours and minutes on the date object
    date?.setHours(hours, minutes, 0, 0); // Setting seconds and milliseconds to 0

    return date as Date;
  }

  public adjustDateForGMTOffset(dateString: string): string {
    const myDate = new Date(dateString);
    const gmtOffset = myDate.getTimezoneOffset(); // Get the offset in minutes
    // Convert minutes to milliseconds
    const offsetInMilliseconds = gmtOffset * 60 * 1000;

    // Add the offset to the date
    const adjustedDate = new Date(myDate.getTime() - offsetInMilliseconds);
    return adjustedDate.toISOString().split("T")[0];
  }

  public CamelString(str: string): string {
    if (!str) return "";
    return str
      .split(" ") // Split into words
      .map((word) => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase()) // Capitalize each word
      .join(" "); // Join back into a string
  }

  public NormalizeToStringArray(val: any): string[] | undefined {
    if (val === undefined || val === null) return undefined;

    // If already an array, convert all to strings
    if (Array.isArray(val)) {
      return val
        .map((v) => (v !== undefined && v !== null ? String(v) : ''))
        .filter(Boolean);
    }

    // If it's a comma-separated string
    if (typeof val === 'string') {
      return val
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
    }

    // If it's a SharePoint REST object with results: []
    if (val && typeof val === 'object' && Array.isArray(val.results)) {
      return val.results.map((v: any) => String(v)).filter(Boolean);
    }

    return undefined;
  }

  public removeWhitespaces(str: string): string {
    return str.replace(/\s+/g, '');
  }

  public getCompanyCode(companyTitle?: string): string {
    if (!companyTitle) return 'UNK';
    const letters = String(companyTitle).replace(/[^A-Za-z]/g, '').toUpperCase();
    return letters.slice(0, 3) || 'UNK';
  }

  public formatYYYYMMDD(d: Date): string {
    const yyyy = d.getFullYear();
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    const dd = String(d.getDate()).padStart(2, '0');
    return `${yyyy}${mm}${dd}`;
  }

  public async generateCoralReferenceNumber(spHttpClient: SPHttpClient, webUrl: string, listTitle: string,
    finalRecord: { Id: number; Created?: string | Date }, companyTitle?: string, formName?: string): Promise<string> {
    const companyCode = this.getCompanyCode(companyTitle);
    const createdDate = finalRecord?.Created
      ? new Date(finalRecord.Created as any)
      : new Date();

    const yyyymmdd = this.formatYYYYMMDD(createdDate);
    const prefix = `${companyCode}-HSE-${formName}-${yyyymmdd}-`;
    const esc = (s: string) => s.replace(/'/g, "''");

    // Get the last reference for this date and prefix, then increment NN
    const query = `?$select=Id,CoralReferenceNumber` +
      `&$filter=startswith(CoralReferenceNumber,'${esc(prefix)}')` +
      `&$orderby=CoralReferenceNumber desc` +
      `&$top=1`;

    const reader = new SPCrudOperations(spHttpClient, webUrl, listTitle, query);
    const items: Array<{ Id: number; CoralReferenceNumber?: string }> = await reader._getItemsWithQuery();

    let next = 1;
    if (Array.isArray(items) && items.length) {
      const last = String(items[0]?.CoralReferenceNumber || '');
      const lastNN = last.split('-').pop();
      const parsed = lastNN ? parseInt(lastNN, 10) : NaN;
      if (Number.isFinite(parsed)) next = parsed + 1;
    }
    const nnStr = String(next).padStart(2, '0');
    return `${prefix}${nnStr}`;
  }

  // Convenience: compute and immediately update the item’s CoralReferenceNumber
  public async assignCoralReferenceNumber(spHttpClient: SPHttpClient, webUrl: string, listTitle: string, finalRecord: { Id: number; Created?: string | Date },
    companyTitle?: string, formName?: string
  ): Promise<string> {
    const coralRef = await this.generateCoralReferenceNumber(
      spHttpClient,
      webUrl,
      listTitle,
      finalRecord,
      companyTitle,
      formName
    );

    const updater = new SPCrudOperations(spHttpClient, webUrl, listTitle, '');
    await updater._updateItem(String(finalRecord.Id), { CoralReferenceNumber: coralRef });
    return coralRef;
  }

  // Read formId from the page URL so the form can be deep-linked
  public getQueryNumber(name: string): number | undefined {
    try {
      const href = (window.top?.location?.href) || window.location.href;
      const v = new URL(href).searchParams.get(name) || undefined;
      const n = v != null ? Number(v) : NaN;
      return Number.isFinite(n) ? n : undefined;
    } catch { return undefined; }
  }

  public parseLocalDate_ddMMyyyy(dateStr: string): Date | undefined {
    // "DD/MM/YYYY"
    const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(dateStr);
    if (!m) return undefined;
    const [, dd, mm, yyyy] = m.map(Number) as unknown as [number, number, number, number];
    return new Date(yyyy, mm - 1, dd); // local time
  }

  public parseLocalDate_yyyyMMdd(dateStr: string): Date | undefined {
    // "YYYY-MM-DD"
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateStr);
    if (!m) return undefined;
    const [, yyyy, mm, dd] = m.map(Number) as unknown as [number, number, number, number];
    return new Date(yyyy, mm - 1, dd); // local time
  }

  public parseLocalDate_mmddyyyy(dateStr: string): Date | undefined {
    // "MM/DD/YYYY"
    const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(dateStr);
    if (!m) return undefined;
    const [, mm, dd, yyyy] = m.map(Number) as unknown as [number, number, number, number];
    return new Date(yyyy, mm - 1, dd); // local time
  }

  public combineDateAndTime(dateStr: string, timeStr: string): Date | null {
    // supports "YYYY-MM-DD" or "DD/MM/YYYY", time "HH:mm" or "HH:mm:ss"
    let y: number, m: number, d: number;
    if (/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
      const [yy, mm, dd] = dateStr.split('-').map(Number);
      y = yy; m = mm; d = dd;
    } else if (/^\d{2}\/\d{2}\/\d{4}$/.test(dateStr)) {
      const [dd, mm, yy] = dateStr.split('/').map(Number);
      y = yy; m = mm; d = dd;
    } else {
      const parsed = new Date(dateStr);
      if (isNaN(parsed.getTime())) return null;
      y = parsed.getFullYear(); m = parsed.getMonth() + 1; d = parsed.getDate();
    }

    const [hh = 0, mi = 0, ss = 0] = timeStr.split(':').map(v => parseInt(v || '0', 10));
    return new Date(y, m - 1, d, hh, mi, ss, 0); // local Date
  }

  public parseTimeToMinutes(time?: string): number {
    if (!time) return NaN;
    const m = /^(\d{1,2}):(\d{2})(?::\d{2})?$/.exec(time.trim());
    if (!m) return NaN;
    const h = Number(m[1]), min = Number(m[2]);
    return h * 60 + min;
  }

  public toISO = (v?: any): string | undefined => {
    if (!v) return undefined;
    const d = new Date(v);
    return isNaN(d.getTime()) ? undefined : d.toISOString(); // matches your onSelectDate -> toISOString
  };

  public toHHmm = (v?: any): string => {
    if (!v) return '';
    const d = new Date(v);
    if (isNaN(d.getTime())) return '';
    const hh = String(d.getHours()).padStart(2, '0');
    const mm = String(d.getMinutes()).padStart(2, '0');
    return `${hh}:${mm}`;
  };

  public toPersona = (obj?: { Id?: any; Title?: string; EMail?: string; FullName?: string; displayName?: string }): IPersonaProps | undefined => {
    if (!obj) return undefined;
    const text = obj.FullName || obj.Title || obj.displayName || '';
    const email = obj.EMail || '';
    const id = obj.Id != null ? String(obj.Id) : text;
    return { text, secondaryText: email, id } as IPersonaProps;
  };

  // Helper: normalize SP person field (single, array, or {results:[]}) to IPersonaProps[]
  public toPersonaArray = (val: any): IPersonaProps[] => {
    if (!val) return [];
    const mapOne = (o: any) => this.toPersona(o);
    if (Array.isArray(val)) return val.map(mapOne).filter(Boolean) as IPersonaProps[];
    if (Array.isArray(val?.results)) return val.results.map(mapOne).filter(Boolean) as IPersonaProps[];
    const one = mapOne(val);
    return one ? [one] : [];
  };

}
