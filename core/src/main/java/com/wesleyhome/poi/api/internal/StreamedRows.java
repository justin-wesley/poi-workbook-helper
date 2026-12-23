package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.RowGenerator;

import java.lang.ref.WeakReference;
import java.util.ArrayList;
import java.util.Iterator;
import java.util.List;
import java.util.Objects;
import java.util.Set;
import java.util.function.BiConsumer;
import java.util.function.Consumer;
import java.util.function.Supplier;
import java.util.stream.Stream;

/**
 * The rows at the end of a sheet that are generated only while a workbook is written.
 *
 * @param firstRow     counted from 0
 * @param styles       the named styles for these rows
 * @param blankColumns which cells the only row of a table without items has, besides its last one
 */
record StreamedRows<T>(int firstRow, Source<T> source, BiConsumer<RowGenerator, ? super T> writeRow, CellStyleManager styles, Wording wording,
                       Set<Integer> blankColumns) {

    /** What messages call these rows. */
    enum Wording {
        ITEMS("streamRows", "The function of streamRows", "inside the function of streamRows", "streamRows has more items",
            "The items of streamRows", "The supplier of streamRowsFrom"),
        RECORDS("a streamed report", "The code of a streamed report", "while the report writes its record", "The report has more records",
            "The records of the streamed report", "The supplier of the streamed report");

        final String owner;
        final String writer;
        final String whenChangeable;
        final String tooMany;
        final String items;
        final String supplier;

        Wording(String owner, String writer, String whenChangeable, String tooMany, String items, String supplier) {
            this.owner = owner;
            this.writer = writer;
            this.whenChangeable = whenChangeable;
            this.tooMany = tooMany;
            this.items = items;
            this.supplier = supplier;
        }
    }

    /** What the items come from, once for each workbook. */
    interface Source<T> {
        void forEach(Consumer<? super T> action);
    }

    /** The iterators that returned an item, of all streamed rows of a workbook generator. */
    static final class UsedIterators {
        /** Weak, because an iterator can hold much, such as the result of a query. */
        private final List<WeakReference<Iterator<?>>> iterators = new ArrayList<>();

        /** Not by equals, which can be the same for others, or change while the iterator is used. */
        boolean contains(Iterator<?> iterator) {
            iterators.removeIf(used -> used.get() == null);
            return iterators.stream().anyMatch(used -> used.get() == iterator);
        }

        void add(Iterator<?> iterator) {
            iterators.add(new WeakReference<>(iterator));
        }
    }

    record Items<T>(Iterable<T> items, UsedIterators used, Wording wording) implements Source<T> {
        Items {
            Objects.requireNonNull(items, "items");
        }

        @Override
        public void forEach(Consumer<? super T> action) {
            Iterator<T> iterator = items.iterator();
            if (used.contains(iterator)) {
                throw new IllegalStateException(wording.items + " are used up already, by an earlier workbook or another sheet, because their "
                    + "iterator() returns the same iterator again. Pass a collection, or a source that starts from the beginning each time");
            }
            if (iterator.hasNext()) {
                // Not for an empty one, which all empty lists share.
                used.add(iterator);
            }
            iterator.forEachRemaining(action);
        }
    }

    record Streams<T>(Supplier<? extends Stream<? extends T>> streams, Wording wording) implements Source<T> {
        Streams {
            Objects.requireNonNull(streams, "streams");
        }

        @Override
        public void forEach(Consumer<? super T> action) {
            try (Stream<? extends T> stream = Objects.requireNonNull(streams.get(), wording.supplier + " returned null")) {
                stream.sequential().forEachOrdered(action);
            }
        }
    }
}
