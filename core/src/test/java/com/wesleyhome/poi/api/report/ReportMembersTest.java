package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.outside.PrivateMembers;
import com.wesleyhome.poi.api.report.annotations.Report;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;

import static com.wesleyhome.poi.api.report.ReportSheets.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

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

        assertThat(headers(sheet)).containsExactly("ACTIVE", "FULL NAME");
        assertThat(rowTexts(sheet, 4)).containsExactly("TRUE", "Ada Lovelace");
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

        assertThat(headers(sheet)).containsExactly("ZONE", "Child area", "EXTRA", "KIND", "Child label");
    }

    @Test
    void readsOverriddenMembersFromTheSubclass() {
        assertThat(rowTexts(sheetOf(Child.class, new Child()), 4))
            .containsExactly("base zone", "child area", "child extra", "child kind", "child label");
    }

    @Report(sheetName = "Methods")
    record Line(@ReportColumn int quantity, @ReportColumn double price, String note) {
        @ReportColumn
        double total() {
            return quantity * price;
        }

        @Override
        @ReportColumn(columnHeader = "Remark")
        public String note() {
            return "(" + note + ")";
        }
    }

    @Test
    void readsMethodsOfARecordAfterItsComponents() {
        XSSFSheet sheet = sheetOf(Line.class, new Line(2, 1.5, "ok"));

        assertThat(headers(sheet)).containsExactly("QUANTITY", "PRICE", "Remark", "TOTAL");
        assertThat(rowTexts(sheet, 4)).containsExactly("2", "1.50", "(ok)", "3.00");
    }

    @Report(sheetName = "Methods")
    static class AlmostGetters {
        @ReportColumn
        boolean issue() {
            return true;
        }

        @ReportColumn
        String get() {
            return "got";
        }

        @ReportColumn
        boolean is() {
            return false;
        }

        @ReportColumn
        String getaway() {
            return "car";
        }

        @ReportColumn
        String isolated() {
            return "alone";
        }

        @ReportColumn
        String getURL() {
            return "address";
        }
    }

    @Test
    void namesAPropertyAfterTheMethodUnlessItIsAGetter() {
        assertThat(new AnnotatedReportConfiguration<>(AlmostGetters.class).columns())
            .extracting(ColumnConfiguration::getPropertyName)
            .containsExactly("URL", "get", "getaway", "is", "isolated", "issue");
        assertThat(rowTexts(sheetOf(AlmostGetters.class, new AlmostGetters()), 4))
            .containsExactly("address", "got", "car", "FALSE", "alone", "TRUE");
    }

    @Report
    static class WithParameter {
        @ReportColumn
        String getName(String language) {
            return language;
        }
    }

    @Report
    static class WithoutResult {
        @ReportColumn
        void refresh() {
        }
    }

    @Report
    static class SamePropertyTwice {
        @ReportColumn
        String getName() {
            return "getter";
        }

        @ReportColumn
        String name() {
            return "method";
        }
    }

    @Test
    void rejectsMethodsThatCannotBeAColumn() {
        assertThatThrownBy(() -> new AnnotatedReportConfiguration<>(WithParameter.class).columns())
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("getName(");
        assertThatThrownBy(() -> new AnnotatedReportConfiguration<>(WithoutResult.class).columns())
            .isInstanceOf(IllegalArgumentException.class).hasMessageContaining("refresh(");
    }

    @Test
    void rejectsTwoMethodsForTheSameProperty() {
        assertThatThrownBy(() -> new AnnotatedReportConfiguration<>(SamePropertyTwice.class).columns())
            .isInstanceOf(IllegalArgumentException.class)
            .hasMessageContaining("getName()").hasMessageContaining(".name()");
    }

    interface HasLabel<V> {
        V getLabel();
    }

    @Report(sheetName = "Generic")
    static class Labelled implements HasLabel<String> {
        @Override
        @ReportColumn
        public String getLabel() {
            return "label";
        }
    }

    @Test
    void readsAGetterThatImplementsAGenericOneOnce() {
        assertThat(rowTexts(sheetOf(Labelled.class, new Labelled()), 4)).containsExactly("label");
    }

    static class BaseTotals {
        @ReportColumn
        int zulu() {
            return 1;
        }

        @ReportColumn
        int getMike() {
            return 2;
        }

        @ReportColumn
        int alpha() {
            return 3;
        }
    }

    @Report(sheetName = "Order")
    static class Totals extends BaseTotals {
        @ReportColumn
        int yankee() {
            return 4;
        }

        @ReportColumn
        int getBravo() {
            return 5;
        }

        @Override
        @ReportColumn(columnHeader = "Own zulu")
        int zulu() {
            return 6;
        }

        @ReportColumn
        int charlie() {
            return 7;
        }
    }

    /** The JVM lists methods in an order that can change from run to run, so it must not decide. */
    @Test
    void ordersMethodsByPropertyNameWithInheritedOnesFirst() {
        XSSFSheet sheet = sheetOf(Totals.class, new Totals());

        assertThat(headers(sheet)).containsExactly("ALPHA", "MIKE", "Own zulu", "BRAVO", "CHARLIE", "YANKEE");
        assertThat(rowTexts(sheet, 4)).containsExactly("3", "2", "6", "5", "7", "4");
    }

    abstract static class Generic<V> {
        @ReportColumn(columnHeader = "Generic")
        public abstract V getValue();
    }

    @Report(sheetName = "Generic")
    static class Specific extends Generic<Integer> {
        @Override
        @ReportColumn(columnHeader = "Specific")
        public Integer getValue() {
            return 3;
        }
    }

    @Test
    void takesTheAnnotationOfTheMostSpecificMethod() {
        assertThat(headers(sheetOf(Specific.class, new Specific()))).containsExactly("Specific");
    }

    @Test
    void readsPrivateMembersOfAnotherPackage() {
        assertThat(rowTexts(sheetOf(PrivateMembers.class, new PrivateMembers()), 4)).containsExactly("field", "'method'");
    }

    @Report(sheetName = "Is")
    static class NotBoolean {
        @ReportColumn
        String isOpen() {
            return "maybe";
        }
    }

    @Test
    void takesOnlyABooleanIsMethodForAGetter() {
        XSSFSheet sheet = sheetOf(NotBoolean.class, new NotBoolean());

        assertThat(headers(sheet)).containsExactly("IS OPEN");
        assertThat(text(sheet, "A4")).isEqualTo("maybe");
    }
}
