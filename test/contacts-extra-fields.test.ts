// Fields added on 2026-12-12 at the owner's request: birthday, other dates,
// related names, nickname, job title, web and social profiles, photo presence,
// groups. And the two calendar additions of the same day: repeating events and
// the European zones.

import ICAL from "ical.js";
import { describe, expect, it } from "vitest";
import { parseVCard } from "../src/dav/vcard";
import {
  applyRecurrence,
  buildVEvent,
  isSupportedTimezone,
  localTimeToUtc,
} from "../src/dav/icalendar";

const APPLE_CARD = [
  "BEGIN:VCARD",
  "VERSION:3.0",
  "N:Doe;Jane;;;",
  "FN:Jane Doe",
  "NICKNAME:JD",
  "TITLE:Manager",
  "BDAY;VALUE=date:1985-03-12",
  "item1.X-ABDATE;type=pref:2010-06-12",
  "item1.X-ABLabel:_$!<Anniversary>!$_",
  "item2.X-ABRELATEDNAMES:John Doe",
  "item2.X-ABLabel:_$!<Spouse>!$_",
  "item3.URL;type=pref:https://example.invalid",
  "item3.X-ABLabel:_$!<HomePage>!$_",
  "X-SOCIALPROFILE;type=instagram;x-user=janed:http://instagram.com/janed",
  "PHOTO;ENCODING=b;TYPE=JPEG:QUJD",
  "END:VCARD",
].join("\r\n");

describe("the extra contact fields", () => {
  const card = parseVCard(APPLE_CARD);

  it("reads the birthday, nickname and job title", () => {
    expect(card.birthday).toBe("1985-03-12");
    expect(card.nickname).toBe("JD");
    expect(card.jobTitle).toBe("Manager");
  });

  it("reads labelled dates, related names and links through their group", () => {
    expect(card.dates).toEqual([{ value: "2010-06-12", label: "Anniversary" }]);
    expect(card.relatedNames).toEqual([{ value: "John Doe", label: "Spouse" }]);
    expect(card.urls).toEqual([
      { value: "https://example.invalid", label: "HomePage" },
    ]);
  });

  it("reads social profiles and says a photo exists without returning it", () => {
    expect(card.socialProfiles).toEqual([
      { service: "instagram", user: "janed", url: "http://instagram.com/janed" },
    ]);
    expect(card.hasPhoto).toBe(true);
    expect(JSON.stringify(card)).not.toContain("QUJD");
  });

  it("writes a birthday with no known year as --MM-DD", () => {
    const noYear = parseVCard(
      APPLE_CARD.replace(
        "BDAY;VALUE=date:1985-03-12",
        "BDAY;X-APPLE-OMIT-YEAR=1604:1604-03-12",
      ),
    );
    expect(noYear.birthday).toBe("--03-12");
  });

  it("reads an Apple group and its member uids", () => {
    const group = parseVCard(
      [
        "BEGIN:VCARD",
        "VERSION:3.0",
        "N:Famille;;;;",
        "FN:Famille",
        "X-ADDRESSBOOKSERVER-KIND:group",
        "X-ADDRESSBOOKSERVER-MEMBER:urn:uuid:AAAA-1",
        "X-ADDRESSBOOKSERVER-MEMBER:urn:uuid:BBBB-2",
        "END:VCARD",
      ].join("\r\n"),
    );
    expect(group.kind).toBe("group");
    expect(group.memberUids).toEqual(["AAAA-1", "BBBB-2"]);
  });

  it("leaves every new field empty on a card without them", () => {
    const bare = parseVCard("BEGIN:VCARD\r\nVERSION:3.0\r\nFN:X\r\nEND:VCARD");
    expect(bare.birthday).toBeNull();
    expect(bare.dates).toEqual([]);
    expect(bare.hasPhoto).toBe(false);
    expect(bare.kind).toBeNull();
    expect(bare.memberUids).toEqual([]);
  });
});

describe("Europe/Paris", () => {
  it("is a supported zone", () => {
    expect(isSupportedTimezone("Europe/Paris")).toBe(true);
  });

  it("is UTC+1 in winter and UTC+2 in summer", () => {
    expect(localTimeToUtc("2026-12-15T09:00:00", "Europe/Paris")).toBe(
      Date.UTC(2026, 11, 15, 8, 0, 0) / 1000,
    );
    expect(localTimeToUtc("2027-07-15T09:00:00", "Europe/Paris")).toBe(
      Date.UTC(2027, 6, 15, 7, 0, 0) / 1000,
    );
  });

  it("changes on the last Sundays of March and October", () => {
    // 28 March 2027 and 31 October 2027 are the last Sundays.
    expect(localTimeToUtc("2027-03-28T01:30:00", "Europe/Paris")).toBe(
      Date.UTC(2027, 2, 28, 0, 30, 0) / 1000,
    );
    expect(localTimeToUtc("2027-03-28T04:00:00", "Europe/Paris")).toBe(
      Date.UTC(2027, 2, 28, 2, 0, 0) / 1000,
    );
    expect(localTimeToUtc("2027-10-31T04:00:00", "Europe/Paris")).toBe(
      Date.UTC(2027, 9, 31, 3, 0, 0) / 1000,
    );
  });
});

describe("a repeating new event", () => {
  function event(allDay: boolean) {
    return buildVEvent({
      summary: "Anniversaire",
      startLocal: "2027-03-12T00:00:00",
      endLocal: "2027-03-12T00:00:00",
      tzid: allDay ? null : "Europe/Paris",
      allDay,
      location: null,
      description: null,
      participants: null,
      alarms: undefined,
      sequence: 0,
    });
  }

  it("writes a yearly rule with no end", () => {
    const vevent = event(true);
    applyRecurrence(vevent, { frequency: "YEARLY" }, true);
    expect(String(vevent.getFirstPropertyValue("rrule"))).toBe("FREQ=YEARLY");
  });

  it("writes an interval and a count", () => {
    const vevent = event(false);
    applyRecurrence(vevent, { frequency: "WEEKLY", interval: 2, count: 10 }, false);
    expect(String(vevent.getFirstPropertyValue("rrule"))).toBe(
      "FREQ=WEEKLY;COUNT=10;INTERVAL=2",
    );
  });

  it("writes the last day as a UTC end of day on a timed event", () => {
    const vevent = event(false);
    applyRecurrence(vevent, { frequency: "MONTHLY", untilDate: "2027-12-31" }, false);
    const rule = vevent.getFirstPropertyValue("rrule") as InstanceType<
      typeof ICAL.Recur
    >;
    expect(rule.until?.toICALString()).toBe("20271231T235959Z");
  });
});
