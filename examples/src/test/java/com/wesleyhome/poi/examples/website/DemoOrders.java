package com.wesleyhome.poi.examples.website;

import java.time.LocalDate;
import java.util.List;

/** The orders in the demo of the website, whose class differs for each of its reports. */
public final class DemoOrders {
    private DemoOrders() {
    }

    public interface Constructor<T> {
        T create(String product, LocalDate ordered, int quantity, double price);
    }

    public static <T> List<T> of(Constructor<T> order) {
        return List.of(
            order.create("USB cable", LocalDate.of(2026, 1, 5), 3, 12),
            order.create("Keyboard", LocalDate.of(2026, 1, 9), 1, 80),
            order.create("Monitor", LocalDate.of(2026, 1, 12), 2, 249));
    }
}
