/*
 * Thoughtrons add-in — ribbon button handlers (V1.5).
 *
 * The full library lives in the taskpane (taskpane.html). The ribbon only
 * exposes the 5 most-used insert actions plus the 4 classification banners
 * as one-click buttons.
 *
 * To add a NEW slide layout to the LIBRARY: just add an entry to
 * build_slides.js — it appears in the taskpane automatically.
 *
 * To promote a layout to a RIBBON QUICK-INSERT button: also add
 *   1) a Button to manifest.xml under GroupQuick
 *   2) an Office.actions.associate(...) line below
 */

Office.onReady(function () {
  // Quick-insert (ribbon Group: Quick Insert)
  Office.actions.associate("insertCover",                handlerFor("cover"));
  Office.actions.associate("insertSectionDivider",       handlerFor("section_divider"));
  Office.actions.associate("insertTwoColumn",            handlerFor("two_column"));
  Office.actions.associate("insertStatsGrid",            handlerFor("stats_grid"));
  Office.actions.associate("insertClosing",              handlerFor("closing"));

  // Classification (ribbon Group: Classification > menu)
  Office.actions.associate("insertClassifyUnclassified", handlerFor("classify_unclassified"));
  Office.actions.associate("insertClassifyInternal",     handlerFor("classify_internal"));
  Office.actions.associate("insertClassifyRestricted",   handlerFor("classify_restricted"));
  Office.actions.associate("insertClassifyConfidential", handlerFor("classify_confidential"));
});

function handlerFor(slideKey) {
  return function (event) {
    insertSlide(slideKey)
      .catch(function (err) { console.error("Thoughtrons add-in error:", err); })
      .finally(function () {
        // ALWAYS call event.completed() — otherwise the ribbon button stays
        // disabled until PowerPoint times out the action.
        event.completed();
      });
  };
}

function insertSlide(slideKey) {
  return new Promise(function (resolve, reject) {
    var b64 = (window.ThoughtronsSlides || {})[slideKey];
    if (!b64) return reject(new Error("Unknown slide template: " + slideKey));
    PowerPoint.run(function (context) {
      // Inserts after the currently selected slide.
      context.presentation.insertSlidesFromBase64(b64, {
        formatting: PowerPoint.InsertSlideFormatting.useDestinationTheme,
      });
      return context.sync().then(resolve);
    }).catch(reject);
  });
}
