import { z } from "zod";
import { IdentifierSchema } from "./primitives.js";

export const WordCitationSourceTypeSchema = z.enum([
  "Book",
  "BookSection",
  "JournalArticle",
  "ArticleInAPeriodical",
  "ConferenceProceedings",
  "Report",
  "InternetSite",
  "DocumentFromInternetSite",
  "ElectronicSource",
  "Misc",
]);
export type WordCitationSourceType = z.infer<typeof WordCitationSourceTypeSchema>;

export const WordCitationAuthorSchema = z.strictObject({
  first: z.string().max(128).optional(),
  middle: z.string().max(128).optional(),
  last: z.string().max(128).optional(),
  corporate: z.string().max(256).optional(),
});
export type WordCitationAuthor = z.infer<typeof WordCitationAuthorSchema>;

export const WordCitationSourceSchema = z.strictObject({
  tag: IdentifierSchema,
  sourceType: WordCitationSourceTypeSchema,
  title: z.string().min(1).max(512),
  authors: z.array(WordCitationAuthorSchema).max(64).optional(),
  year: z.string().max(32).optional(),
  city: z.string().max(128).optional(),
  publisher: z.string().max(256).optional(),
  journalName: z.string().max(256).optional(),
  volume: z.string().max(64).optional(),
  issue: z.string().max(64).optional(),
  pages: z.string().max(64).optional(),
  url: z.string().max(1024).optional(),
  standardNumber: z.string().max(128).optional(),
  guid: z.string().max(64).optional(),
  lcid: z.string().max(16).optional(),
});
export type WordCitationSource = z.infer<typeof WordCitationSourceSchema>;

export const WordBibliographyStyleSchema = z.enum([
  "APA",
  "MLA",
  "GB7714",
  "Chicago",
  "IEEE",
]);
export type WordBibliographyStyle = z.infer<typeof WordBibliographyStyleSchema>;

export const WordBibliographySchema = z.strictObject({
  style: WordBibliographyStyleSchema.optional(),
  sources: z.array(WordCitationSourceSchema).max(1000),
});
export type WordBibliography = z.infer<typeof WordBibliographySchema>;
