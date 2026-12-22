package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;

class ReportMembersTest {

    @Report(sheetName = "Both")
    static class FieldAndGetter {
        @ReportColumn(columnHeader = "Field")
        private final String name = "field";
        @ReportColumn(columnHeader = "Active")
        private final boolean isActive = true;

        @ReportColumn(columnHeader = "Getter")
        public String getName() {
            return "getter";
        }

        @ReportColumn(columnHeader = "Active getter")
        public boolean isActive() {
            return isActive;
        }
    }

    @Test
    void prefersTheFieldWhenItsGetterIsAnnotatedToo() {
        XSSFSheet sheet = sheetOf(FieldAndGetter.class, new FieldAndGetter());

        assertThat(headers(sheet)).containsExactly("Field", "Active");
        assertThat(text(sheet, "A4")).isEqualTo("field");
    }

    @Report(sheetName = "Getters")
    public static class WithWriteOnlyProperty {
        private String accessCode;

        public void setAccessCode(String accessCode) {
            this.accessCode = accessCode;
        }

        @ReportColumn
        public String getFullName() {
            return "Ada Lovelace";
        }

        @ReportColumn
        public boolean isActive() {
            return true;
        }
    }

    @Test
    void readsGettersOfAClassWithAWriteOnlyProperty() {
        XSSFSheet sheet = sheetOf(WithWriteOnlyProperty.class, new WithWriteOnlyProperty());

        assertThat(headers(sheet)).containsExactlyInAnyOrder("FULL NAME", "ACTIVE");
        assertThat(rowTexts(sheet, 4)).containsExactlyInAnyOrder("Ada Lovelace", "TRUE");
    }

    @Report(sheetName = "Getters")
    private static class NotPublic {
        @ReportColumn
        public String getName() {
            return "Ada";
        }
    }

    @Test
    void readsGettersOfANonPublicClass() {
        assertThat(text(sheetOf(NotPublic.class, new NotPublic()), "A4")).isEqualTo("Ada");
    }

    @Report(sheetName = "Getters")
    static class NonPublicGetter {
        @ReportColumn
        String getName() {
            return "Ada";
        }
    }

    @Test
    void readsNonPublicGetters() {
        assertThat(text(sheetOf(NonPublicGetter.class, new NonPublicGetter()), "A4")).isEqualTo("Ada");
    }

    @Report(sheetName = "Records")
    record Row(@ReportColumn String zeta, @ReportColumn boolean isActive, @ReportColumn int count, @ReportColumn String alpha) {
    }

    @Test
    void readsRecordComponentsInOrder() {
        XSSFSheet sheet = sheetOf(Row.class, new Row("z", true, 3, "a"));

        assertThat(headers(sheet)).containsExactly("ZETA", "IS ACTIVE", "COUNT", "ALPHA");
        assertThat(rowTexts(sheet, 4)).containsExactly("z", "TRUE", "3", "a");
    }

    static class Base {
        @ReportColumn
        private final String zone = "base zone";
        @ReportColumn
        protected final String area = "base area";

        @ReportColumn
        public String getLabel() {
            return "base label";
        }

        @ReportColumn
        public String getKind() {
            return "base kind";
        }
    }

    @Report(sheetName = "Inherited")
    static class Child extends Base {
        @ReportColumn
        private final String extra = "child extra";
        @ReportColumn(columnHeader = "Child area")
        private final String area = "child area";

        @Override
        public String getKind() {
            return "child kind";
        }

        @Override
        @ReportColumn(columnHeader = "Child label")
        public String getLabel() {
            return "child label";
        }
    }

    @Test
    void putsInheritedFieldsFirstAndGettersLast() {
        XSSFSheet sheet = sheetOf(Child.class, new Child());

        assertThat(headers(sheet)).startsWith("ZONE", "Child area", "EXTRA").hasSize(5);
        assertThat(headers(sheet).subList(3, 5)).containsExactlyInAnyOrder("Child label", "KIND");
    }

    @Test
    void readsOverriddenMembersFromTheSubclass() {
        assertThat(rowTexts(sheetOf(Child.class, new Child()), 4))
            .containsExactlyInAnyOrder("base zone", "child area", "child extra", "child label", "child kind");
    }
}
