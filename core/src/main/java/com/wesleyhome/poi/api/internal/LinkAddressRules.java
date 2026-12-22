package com.wesleyhome.poi.api.internal;

import java.net.URI;
import java.net.URISyntaxException;
import java.util.Optional;
import java.util.regex.Pattern;

/** What Excel demands of the address of a link in an .xlsx file. It does not open a file that breaks one of these rules. */
public final class LinkAddressRules {
    private static final int MAX_LENGTH = 8192;
    private static final int MAX_LENGTH_IN_MESSAGE = 200;
    /** A surrogate matches only without its other half, because the pattern looks at whole characters. */
    private static final Pattern REFUSED_CHARACTER = Pattern.compile("[\\uD800-\\uDFFF\\uFFFE\\uFFFF]");

    private LinkAddressRules() {
    }

    /** The address as it is written to the file. */
    static String toWritten(String address) {
        return address.replace(" ", "%20");
    }

    /** Says what is wrong with the address, including the address, as the end of a sentence about the link. */
    public static Optional<String> problemOf(String address) {
        return reasonOf(toWritten(address))
            .map(reason -> String.format("has an invalid address: '%s' %s", abbreviate(address), reason));
    }

    private static String abbreviate(String address) {
        return address.length() <= MAX_LENGTH_IN_MESSAGE ? address : address.substring(0, MAX_LENGTH_IN_MESSAGE - 3) + "...";
    }

    private static Optional<String> reasonOf(String address) {
        if (address.length() > MAX_LENGTH) {
            return Optional.of("has more than " + MAX_LENGTH + " characters, counting escaped ones as written");
        }
        if (REFUSED_CHARACTER.matcher(address).find()) {
            return Optional.of("has a character that Excel does not allow");
        }
        String authority;
        try {
            authority = new URI(address).getRawAuthority();
        } catch (URISyntaxException e) {
            return Optional.of("is not a valid URI: " + e.getReason() + " at index " + e.getIndex());
        }
        // A login may be escaped, as in https://user:p%40ss@example.com.
        if (authority != null && authority.substring(authority.lastIndexOf('@') + 1).contains("%")) {
            return Optional.of("has an escaped character (%) in its host. In a urlFormattingText, a host or port needs ${raw:...}");
        }
        return Optional.empty();
    }
}
