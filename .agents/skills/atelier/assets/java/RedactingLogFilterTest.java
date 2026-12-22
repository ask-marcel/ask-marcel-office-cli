package com.example.app.infra;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTimeoutPreemptively;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.time.Duration;
import java.util.List;
import java.util.logging.Level;
import org.jboss.logmanager.ExtLogRecord;
import org.jboss.logmanager.formatters.PatternFormatter;
import org.junit.jupiter.api.Test;

class RedactingLogFilterTest {
  private static ExtLogRecord logged(String message, Object... values) {
    var event = new ExtLogRecord(Level.INFO, message, ExtLogRecord.FormatStyle.PRINTF, "test");
    event.setParameters(values);
    event.putMdc("userEmail", "ada@example.test");
    event.putMdc("orderId", "o-1");
    assertTrue(new RedactingLogFilter().isLoggable(event));
    return event;
  }

  private static String message(ExtLogRecord event) {
    return new PatternFormatter("%s").format(event);
  }

  @Test
  void aPersonalFieldInTheContextIsMaskedAndAnOpaqueIdIsKept() {
    var event = logged("order placed");
    assertEquals("[REDACTED]", event.getMdc("userEmail"));
    assertEquals("o-1", event.getMdc("orderId"));
    assertEquals("order placed", message(event));
  }

  @Test
  void aKeyedValueInTheMessageIsMaskedAfterFormatting() {
    assertEquals(
        "signup email=[REDACTED] plan=pro",
        message(logged("signup email=%s plan=%s", "ada@example.test", "pro")));
  }

  @Test
  void aJsonBodyKeepsItsShape() {
    assertEquals(
        "{\"user\": {\"API_KEY\": \"[REDACTED]\", \"plan\": \"pro $1\"}}",
        RedactingLogFilter.redact("{\"user\": {\"API_KEY\": \"k 1\", \"plan\": \"pro $1\"}}"));
  }

  @Test
  void aBearerTokenIsMaskedWhole() {
    assertEquals(
        "Authorization: [REDACTED], status=401",
        RedactingLogFilter.redact("Authorization: Bearer abc.def, status=401"));
  }

  @Test
  void aWordThatOnlyContainsAKeyIsKept() {
    assertEquals(
        "filename=a.txt tokens_used=3 at 10:32",
        RedactingLogFilter.redact("filename=a.txt tokens_used=3 at 10:32"));
  }

  @Test
  void aKeyBehindAnotherKeyIsStillRead() {
    assertEquals(
        "signup failed: email=[REDACTED]",
        RedactingLogFilter.redact("signup failed: email=ada@example.test"));
    assertEquals("error:password=[REDACTED]", RedactingLogFilter.redact("error:password=hunter2"));
  }

  @Test
  void aSecretInAUrlQueryIsMaskedAlone() {
    assertEquals(
        "GET uri=/reset?token=[REDACTED]&x=1",
        RedactingLogFilter.redact("GET uri=/reset?token=abc123&x=1"));
    assertEquals(
        "url=https://x.test/a?email=[REDACTED]",
        RedactingLogFilter.redact("url=https://x.test/a?email=ada@example.test"));
  }

  @Test
  void aCookiePairIsMaskedAlone() {
    assertEquals(
        "Cookie: token=[REDACTED]; b=2", RedactingLogFilter.redact("Cookie: token=abc; b=2"));
  }

  @Test
  void anEscapedQuoteDoesNotEndTheValue() {
    assertEquals(
        "{\"password\":\"[REDACTED]\",\"p\":1}",
        RedactingLogFilter.redact("{\"password\":\"ab\\\"TAILSECRET\",\"p\":1}"));
  }

  @Test
  void aValueWithSpacesIsMaskedToTheNextFieldOrKey() {
    assertEquals(
        "User[name=[REDACTED], address=[REDACTED], id=3]",
        RedactingLogFilter.redact("User[name=Ada Lovelace, address=12 Main Street, id=3]"));
    assertEquals(
        "address=[REDACTED] plan=pro",
        RedactingLogFilter.redact("address=12 Main Street plan=pro"));
    assertEquals(
        "name: [REDACTED] status: 3", RedactingLogFilter.redact("name: Ada Lovelace status: 3"));
  }

  @Test
  void anApostropheDoesNotEndTheValue() {
    assertEquals(
        "User{name='[REDACTED]', id=3}",
        RedactingLogFilter.redact("User{name='Ada O'Brien', id=3}"));
    assertEquals(
        "User[name=[REDACTED], id=3]", RedactingLogFilter.redact("User[name=Ada O'Brien, id=3]"));
  }

  @Test
  void aQuotedMessageKeepsItsClosingQuote() {
    assertEquals(
        "sent 'email=[REDACTED]' twice",
        RedactingLogFilter.redact("sent 'email=ada@example.test' twice"));
  }

  @Test
  void base64PaddingIsNotTheNextKey() {
    assertEquals(
        "Authorization: [REDACTED], status=401",
        RedactingLogFilter.redact("Authorization: Basic YWRhOnNlY3JldA==, status=401"));
    assertEquals(
        "Authorization: [REDACTED] status=401",
        RedactingLogFilter.redact("Authorization: Basic YWRhOnNlY3JldA= status=401"));
  }

  @Test
  void aCutOffQuotedValueIsMaskedToTheEnd() {
    assertEquals(
        "{\"password\":\"[REDACTED]\"", RedactingLogFilter.redact("{\"password\":\"hunter2, and"));
  }

  @Test
  void anEmptyValueIsKept() {
    assertEquals("email=, plan=pro", RedactingLogFilter.redact("email=, plan=pro"));
  }

  @Test
  void aLongMessageOfAnyShapeIsReadInLinearTime() {
    for (String shape :
        List.of(
            "a",
            "a.",
            "\"",
            "'",
            "a=",
            "a:   ",
            "{",
            " ",
            "\\\"",
            "a&",
            "a ",
            "email=",
            "email= \"",
            "email:   ",
            "'email'")) {
      String line = shape.repeat(200_000 / shape.length());
      for (String text : List.of(line, "email=" + line, "email=\"" + line, "email " + line)) {
        assertTimeoutPreemptively(Duration.ofSeconds(30), () -> RedactingLogFilter.redact(text));
      }
    }
  }

  @Test
  void aNullMessageIsAnEmptyLine() {
    assertEquals("", RedactingLogFilter.redact(null));
  }
}
