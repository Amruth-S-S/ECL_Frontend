// Fonts used only by the Outlook Sync screens (exposed as CSS variables, see tailwind.config.ts -> fontFamily.ol-*)
import { Bricolage_Grotesque, DM_Sans } from "next/font/google";

const bricolage = Bricolage_Grotesque({ subsets: ["latin"], variable: "--font-ol-bricolage", display: "swap" });
const dmSans = DM_Sans({ subsets: ["latin"], variable: "--font-ol-dm-sans", display: "swap" });

export const olFontVars = `${bricolage.variable} ${dmSans.variable}`;
