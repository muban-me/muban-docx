package me.muban.docx;

import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Nested;
import org.junit.jupiter.api.Test;

import java.math.BigDecimal;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.LocalTime;
import java.time.ZoneId;
import java.util.Date;
import java.util.Locale;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;

/**
 * Tests for {@link DocxFormatHelper} — the {@code #fmt} helper injected into the SpEL context.
 *
 * <p>The point of these tests is that presentation patterns live in the template: the helper must
 * turn a raw contract value (usually an ISO string) into the shape the pattern asks for, using the
 * document locale for month names and separators.
 */
@DisplayName("DocxFormatHelper")
class DocxFormatHelperTest {

    private static final Locale PL = Locale.forLanguageTag("pl-PL");

    private final DocxFormatHelper format = new DocxFormatHelper(PL);

    // ==================== DATE ====================

    @Nested
    @DisplayName("date()")
    class DateTests {

        @Test
        @DisplayName("numeric pattern")
        void numericPattern() {
            assertThat(format.date(LocalDate.of(2026, 11, 23), "dd.MM.yyyy"))
                    .isEqualTo("23.11.2026");
        }

        @Test
        @DisplayName("MMMM renders the genitive month form used inside a date")
        void genitiveMonth() {
            assertThat(format.date(LocalDate.of(2026, 11, 23), "d MMMM yyyy"))
                    .isEqualTo("23 listopada 2026");
        }

        @Test
        @DisplayName("LLLL renders the stand-alone nominative month form")
        void nominativeMonth() {
            assertThat(format.date(LocalDate.of(2026, 11, 23), "LLLL yyyy"))
                    .isEqualTo("listopad 2026");
        }

        @Test
        @DisplayName("ISO date string is accepted")
        void isoDateString() {
            assertThat(format.date("2026-11-23", "dd.MM.yyyy"))
                    .isEqualTo("23.11.2026");
        }

        @Test
        @DisplayName("ISO date-time string is accepted")
        void isoDateTimeString() {
            assertThat(format.date("2026-11-23T10:15:30", "dd.MM.yyyy HH:mm"))
                    .isEqualTo("23.11.2026 10:15");
        }

        @Test
        @DisplayName("LocalDateTime keeps the time part")
        void localDateTime() {
            assertThat(format.date(LocalDateTime.of(2026, 11, 23, 10, 15), "dd.MM.yyyy HH:mm"))
                    .isEqualTo("23.11.2026 10:15");
        }

        @Test
        @DisplayName("legacy dd.MM.yyyy input is accepted")
        void legacyInput() {
            assertThat(format.date("23.11.2026", "d MMMM yyyy"))
                    .isEqualTo("23 listopada 2026");
        }

        @Test
        @DisplayName("java.util.Date is formatted without shifting the day")
        void utilDate() {
            Date date = Date.from(LocalDate.of(2026, 11, 23)
                    .atStartOfDay(ZoneId.systemDefault())
                    .toInstant());
            assertThat(format.date(date, "dd.MM.yyyy"))
                    .isEqualTo("23.11.2026");
        }

        @Test
        @DisplayName("default pattern when none is given")
        void defaultPattern() {
            assertThat(format.date(LocalDate.of(2026, 11, 23)))
                    .isEqualTo("23.11.2026");
            assertThat(format.date(LocalDate.of(2026, 11, 23), "  "))
                    .isEqualTo("23.11.2026");
        }

        @Test
        @DisplayName("null stays null")
        void nullValue() {
            assertThat(format.date(null, "dd.MM.yyyy")).isNull();
        }

        @Test
        @DisplayName("unparseable value is returned unchanged so the problem stays visible")
        void unparseable() {
            assertThat(format.date("brak daty", "dd.MM.yyyy"))
                    .isEqualTo("brak daty");
        }

        @Test
        @DisplayName("invalid pattern leaves the value unchanged")
        void invalidPattern() {
            assertThat(format.date(LocalDate.of(2026, 11, 23), "dd.MM.yyyy #"))
                    .isEqualTo("2026-11-23");
        }
    }

    // ==================== NUMBER ====================

    @Nested
    @DisplayName("number()")
    class NumberTests {

        @Test
        @DisplayName("pattern with grouping and two decimals, pl_PL separators")
        void grouping() {
            assertThat(normalizeSpaces(format.number(1234.5, "#,##0.00")))
                    .isEqualTo("1 234,50");
        }

        @Test
        @DisplayName("BigDecimal input is formatted exactly")
        void bigDecimal() {
            assertThat(normalizeSpaces(format.number(new BigDecimal("1234567.891"), "#,##0.00")))
                    .isEqualTo("1 234 567,89");
        }

        @Test
        @DisplayName("numeric string with a decimal comma is accepted")
        void numericString() {
            assertThat(normalizeSpaces(format.number("1234,50", "#,##0.00")))
                    .isEqualTo("1 234,50");
        }

        @Test
        @DisplayName("no binary floating point artefacts")
        void noFloatingPointArtifacts() {
            assertThat(format.number(0.1 + 0.2, "0.000"))
                    .isEqualTo("0,300");
        }

        @Test
        @DisplayName("default pattern when none is given")
        void defaultPattern() {
            assertThat(normalizeSpaces(format.number(new BigDecimal("99.9"))))
                    .isEqualTo("99,90");
        }

        @Test
        @DisplayName("null stays null")
        void nullValue() {
            assertThat(format.number(null, "#,##0.00")).isNull();
        }

        @Test
        @DisplayName("non-numeric value is returned unchanged")
        void nonNumeric() {
            assertThat(format.number("nie liczba", "#,##0.00"))
                    .isEqualTo("nie liczba");
        }

        @Test
        @DisplayName("invalid pattern leaves the value unchanged")
        void invalidPattern() {
            assertThat(format.number(new BigDecimal("12.5"), "0.00.00"))
                    .isEqualTo("12.5");
        }
    }

    // ==================== DATE ARITHMETIC ====================

    @Nested
    class DateArithmeticTests {

        @Test
        @DisplayName("toDate keeps a LocalDate as is")
        void toDateFromLocalDate() {
            assertThat(format.toDate(LocalDate.of(2026, 1, 10))).isEqualTo(LocalDate.of(2026, 1, 10));
        }

        @Test
        @DisplayName("toDate narrows a LocalDateTime to its date")
        void toDateFromLocalDateTime() {
            assertThat(format.toDate(LocalDateTime.of(2026, 1, 10, 15, 30)))
                    .isEqualTo(LocalDate.of(2026, 1, 10));
        }

        @Test
        @DisplayName("toDate parses an ISO date string")
        void toDateFromIsoString() {
            assertThat(format.toDate("2026-01-10")).isEqualTo(LocalDate.of(2026, 1, 10));
        }

        @Test
        @DisplayName("toDate parses an offset date-time string")
        void toDateFromOffsetString() {
            assertThat(format.toDate("2026-01-10T15:30:00+01:00"))
                    .isEqualTo(LocalDate.of(2026, 1, 10));
        }

        @Test
        @DisplayName("toDate accepts a legacy dd.MM.yyyy string")
        void toDateFromLegacyString() {
            assertThat(format.toDate("10.01.2026")).isEqualTo(LocalDate.of(2026, 1, 10));
        }

        @Test
        @DisplayName("toDate accepts java.util.Date")
        void toDateFromUtilDate() {
            Date date = Date.from(
                    LocalDate.of(2026, 1, 10).atStartOfDay(ZoneId.systemDefault()).toInstant());
            assertThat(format.toDate(date)).isEqualTo(LocalDate.of(2026, 1, 10));
        }

        @Test
        @DisplayName("toDate rejects null")
        void toDateRejectsNull() {
            assertThatThrownBy(() -> format.toDate(null))
                    .isInstanceOf(IllegalArgumentException.class)
                    .hasMessageContaining("null");
        }

        @Test
        @DisplayName("toDate rejects an unparseable value and names it")
        void toDateRejectsGarbage() {
            assertThatThrownBy(() -> format.toDate("not-a-date"))
                    .isInstanceOf(IllegalArgumentException.class)
                    .hasMessageContaining("not-a-date");
        }

        @Test
        @DisplayName("toDate rejects a value that carries no date")
        void toDateRejectsLocalTime() {
            assertThatThrownBy(() -> format.toDate(LocalTime.of(15, 30)))
                    .isInstanceOf(IllegalArgumentException.class);
        }

        @Test
        @DisplayName("daysBetween counts whole days")
        void daysBetweenCountsDays() {
            assertThat(format.daysBetween("2026-01-10", "2026-03-05")).isEqualTo(54);
        }

        @Test
        @DisplayName("daysBetween is negative when the second date is earlier")
        void daysBetweenNegative() {
            assertThat(format.daysBetween("2026-03-05", "2026-01-10")).isEqualTo(-54);
        }

        @Test
        @DisplayName("daysBetween returns zero for the same day")
        void daysBetweenSameDay() {
            assertThat(format.daysBetween("2026-01-10", "2026-01-10")).isZero();
        }

        @Test
        @DisplayName("daysBetween counts the leap day")
        void daysBetweenLeapDay() {
            assertThat(format.daysBetween("2024-02-28", "2024-03-01")).isEqualTo(2);
        }

        @Test
        @DisplayName("daysBetween accepts mixed input types")
        void daysBetweenMixedTypes() {
            assertThat(format.daysBetween(LocalDate.of(2026, 1, 10), "2026-03-05")).isEqualTo(54);
        }

        @Test
        @DisplayName("daysBetween fails loudly on an unparseable date")
        void daysBetweenRejectsGarbage() {
            assertThatThrownBy(() -> format.daysBetween("not-a-date", "2026-03-05"))
                    .isInstanceOf(IllegalArgumentException.class);
        }

        @Test
        @DisplayName("a Period reports only the day component — that is why daysBetween exists")
        void periodWouldReportOnlyTheDayComponent() {
            LocalDate from = LocalDate.of(2026, 1, 10);
            LocalDate to = LocalDate.of(2026, 3, 5);

            assertThat(from.until(to).getDays()).isEqualTo(23);
            assertThat(format.daysBetween(from, to)).isEqualTo(54);
        }
    }

    // ==================== HELPERS ====================

    /** pl_PL uses a no-break space as the grouping separator; normalise it for readable assertions. */
    private static String normalizeSpaces(String value) {
        return value == null ? null : value.replace('\u00A0', ' ').replace('\u202F', ' ');
    }
}
