package com.wesleyhome.poi.api;

/**
 * A link to put into a cell. Excel allows 65,530 links on a sheet, so any more are written as plain text in the same
 * look.
 *
 * @param address where the link goes. Spaces in it are written as %20. Without an address, only the text is written.
 * @param text    what the cell shows
 */
public record Link(String address, String text) {

    @Override
    public String toString() {
        return text;
    }
}
