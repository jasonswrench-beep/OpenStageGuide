// @ts-check
/**
 * File > Where files are saved: where the guides are kept, where their backup copies are, and the folder the program offers first when it saves
 * a file it made (a Word file, a PDF, a workbook). The folders themselves are chosen in the computer's own folder window, which the program's
 * server opens (scripts/save-places.mjs); this window only shows them and asks for a change.
 */
import { openDialog } from "./dialogs.js";
import { el } from "./menubar.js";
import { get, post } from "./api.js";

/**
 * @typedef {{ guides: string, backups: string, backupsKept: number, exports: string, exportsChosen: boolean, canChoose: boolean, single: boolean }} Places
 */

/**
 * The words of the window, from where things are now. Kept apart from the drawing so a test can read them.
 * @param {Places} p
 */
export function placesWords(p) {
  return {
    guides: {
      heading: "Your guides",
      path: p.guides,
      note: p.single
        ? "The program was started for one guide file, so this folder cannot be changed here."
        : "Each guide is a file in this folder, saved as you work. Choosing another folder closes the guide that is open; the guides already in the old folder stay there, and you can move them into the new one yourself.",
    },
    backups: {
      heading: "Backup copies",
      path: p.backups,
      note: `Beside each guide in the guides folder, the program keeps its last ${p.backupsKept} versions as files that end in .bak. File > Save a backup saves a copy wherever you choose, such as OneDrive or a USB stick.`,
    },
    exports: {
      heading: "Files the program makes",
      path: p.exports,
      note: p.canChoose
        ? `Word files, PDFs, web pages, workbooks and the rest open a Save window, so you choose the place each time. It starts in this folder${p.exportsChosen ? ", the last place you saved to" : ", your Downloads folder, until you save somewhere else"}.`
        : "This computer has no window for choosing a place, so the files the program makes go to your Downloads folder.",
    },
  };
}

/**
 * Open the window. `settle` saves the open guide first (false when it could not); `afterGuides` is run after the guides folder changed.
 * @param {Document} doc @param {{ settle: () => Promise<boolean>, afterGuides: () => Promise<void> | void, say: (message: string, bad?: boolean) => void }} opts
 */
export async function openPlaces(doc, { settle, afterGuides, say }) {
  /** @type {Places} */
  let now;
  try {
    now = await get("places");
  } catch (e) {
    say(/** @type {Error} */ (e).message, true);
    return;
  }
  let guidesChanged = false;
  await openDialog(doc, {
    title: "Where files are saved",
    confirm: "Close",
    cancel: "",
    body: (dialog) => {
      const live = el(doc, "p", { class: "hint", role: "status", "aria-live": "polite" });
      /** @type {HTMLElement[]} */
      const rows = [];
      const draw = () => {
        const w = placesWords(now);
        const section = (/** @type {"guides" | "backups" | "exports"} */ key, /** @type {HTMLElement[]} */ buttons) => {
          const id = `places-${key}`;
          return el(doc, "section", { class: "places-row", "aria-labelledby": `${id}-h` },
            el(doc, "h3", { id: `${id}-h`, text: w[key].heading }),
            el(doc, "p", { class: "places-path", id: `${id}-path`, text: w[key].path }),
            el(doc, "p", { class: "hint", text: w[key].note }),
            ...(buttons.length ? [el(doc, "div", { class: "places-buttons" }, ...buttons)] : []));
        };
        const button = (/** @type {string} */ text, /** @type {string} */ label, /** @type {() => Promise<void>} */ act) => {
          const b = el(doc, "button", { type: "button", text, "aria-label": label });
          b.addEventListener("click", async () => {
            live.textContent = "";
            for (const x of dialog.querySelectorAll("button")) /** @type {HTMLButtonElement} */ (x).disabled = true;
            try {
              await act();
            } catch (e) {
              live.textContent = /** @type {Error} */ (e).message;
            } finally {
              for (const x of dialog.querySelectorAll("button")) /** @type {HTMLButtonElement} */ (x).disabled = false;
            }
          });
          return b;
        };
        const reveal = (/** @type {"guides" | "exports"} */ which) => button("Open the folder", `Open the ${which === "guides" ? "guides" : "saved files"} folder`, async () => {
          await post("places", { action: "reveal", which });
        });
        rows.splice(0, rows.length,
          section("guides", [
            reveal("guides"),
            ...(now.canChoose && !now.single ? [button("Choose another folder...", "Choose another folder for your guides", async () => {
              if (!(await settle())) throw new Error("The guide that is open could not be saved, so the folder was not changed.");
              const answer = await post("places", { action: "guides" });
              now = answer.places;
              if (answer.cancelled) { live.textContent = "The folder was not changed."; return; }
              guidesChanged = true;
              redraw();
              live.textContent = `Your guides are now kept in ${now.guides}.`;
            })] : []),
          ]),
          section("backups", []),
          section("exports", [
            reveal("exports"),
            ...(now.canChoose ? [button("Choose the starting folder...", "Choose the folder the Save window starts in", async () => {
              const answer = await post("places", { action: "exports" });
              now = answer.places;
              if (answer.cancelled) { live.textContent = "The folder was not changed."; return; }
              redraw();
              live.textContent = `The Save window now starts in ${now.exports}.`;
            })] : []),
          ]),
        );
      };
      const holder = el(doc, "div", { class: "places" });
      const redraw = () => { draw(); holder.replaceChildren(...rows); };
      redraw();
      return [holder, live];
    },
    finish: () => true,
  });
  if (guidesChanged) await afterGuides();
}
