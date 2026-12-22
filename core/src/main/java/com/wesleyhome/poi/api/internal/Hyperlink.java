package com.wesleyhome.poi.api.internal;

import lombok.AllArgsConstructor;
import lombok.Builder;
import lombok.Data;

/**
 * A link to put into a cell. Excel allows 65,530 links on a sheet, so any more are written as plain text in the same
 * look, as is one without an address. Spaces in the address are written as %20. In an .xlsx file the address must be a
 * valid URI of at most 8,192 characters, without escaped characters in the host.
 */
@Data
@Builder
@AllArgsConstructor
public class Hyperlink {
    private String url;
    private String linkText;

    public String toString(){
        return linkText;
    }
}
