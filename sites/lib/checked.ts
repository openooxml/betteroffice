import { day } from "../content/generated/checked.json";

/** The day all figures were last measured, written by `bun run measure`. */
export const CHECKED = {
  iso: day,
  text: new Date(day).toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric", timeZone: "UTC" }),
};
