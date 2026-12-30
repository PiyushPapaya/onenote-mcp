// domutils 4 no longer re-exports isTag, which cheerio-select 2 and css-select 5 still take from it.
export * from "../../node_modules/domutils/dist/index.js";
export { isTag } from "domhandler";
