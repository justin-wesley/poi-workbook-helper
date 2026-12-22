package com.wesleyhome.poi.api.internal;

/** Tells which names of sheets are the same. */
public final class SheetNames {

    private SheetNames() {
    }

    /** Equal for names that Excel takes for the same, which are those that would be the same as table headers. */
    public static String toComparable(String sheetName) {
        // Excel can tell \u0130 and i apart, but POI cannot.
        return TableHeaderRules.toComparable(sheetName.replace('\u0130', 'i'));
    }
}
