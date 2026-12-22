package com.example.app.infra;

import io.quarkus.logging.LoggingFilter;
import java.util.Locale;
import java.util.logging.Filter;
import java.util.logging.LogRecord;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import org.jboss.logmanager.ExtLogRecord;
import org.jboss.logmanager.formatters.PatternFormatter;

/**
 * Redaction once, at the logging layer (rule 27; references/privacy.md), as the Bun redactFormat
 * does it: a field is masked when the last word of its key is a secret or a natural identifier, in
 * any case or separator (userEmail, email_address, body.password). It reads the MDC and the
 * key=value and "key": "value" pairs of the message, a URL's query included. A bare value runs to a
 * separator or to the next key, spaces included; one that holds a separator itself belongs in
 * quotes. Copy into infra/, rename the package, and set quarkus.log.console.filter=redact.
 *
 * <p>What it cannot see, so never log it: a value with no key (infof("signup %s", email)), a list
 * or an object under a masked key ("email": ["..."]), and the text of a logged exception, which the
 * formatter prints from the exception itself. Keep personal data out of exception messages.
 */
@LoggingFilter(name = "redact")
public final class RedactingLogFilter implements Filter {
  private static final String MASK = "[REDACTED]";

  /** The message with its parameters in place, and nothing else. */
  private static final PatternFormatter MESSAGE = new PatternFormatter("%s");

  /** Extend with the domain's own. A bare name counts whole: filename and hostname pass. */
  private static final Pattern REDACTED_KEY =
      Pattern.compile(
          "^name$|(password|token|authorization|apikey|secret|email|phone|ssn|iban|card|dob"
              + "|birthdate|address|firstname|lastname|fullname|displayname|surname)$");

  /** A key and its separator. Possessive, and never tried inside a word: linear in the message. */
  private static final Pattern KEY =
      Pattern.compile("(?<![\\w.-])([\\w.-]++)([\"']?+)\\s*+[=:]\\s*+");

  /**
   * Where a bare value stops: a separator, a closing quote (the one in O'Brien is not), or the
   * space or ampersand before the next key. A trailing = is base64 padding, not a key.
   */
  private static final Pattern BARE_END =
      Pattern.compile(
          "[,;{}\\[\\]\\r\\n]|[\"'](?![\\p{L}\\d])"
              + "|(?:&|(?<!\\s)\\s++)(?=[A-Za-z][\\w.-]*+"
              + "(?:=(?![\\s=,;&}\\])]|[\"'](?![\\p{L}\\d])|\\z)|:\\s))");

  @Override
  public boolean isLoggable(LogRecord event) {
    if (event instanceof ExtLogRecord ext) {
      for (String key : ext.getMdcCopy().keySet()) {
        if (isRedacted(key)) {
          ext.putMdc(key, MASK);
        }
      }
      String text = MESSAGE.format(ext);
      String clean = redact(text);
      if (!clean.equals(text)) {
        ext.setMessage(clean, ExtLogRecord.FormatStyle.NO_FORMAT);
      }
    }
    return true;
  }

  static String redact(String text) {
    if (text == null) {
      return "";
    }
    var clean = new StringBuilder();
    Matcher key = KEY.matcher(text);
    int copied = 0;
    int from = 0;
    while (key.find(from)) {
      from = key.end();
      int end = isRedacted(key.group(1)) ? valueEnd(text, from) : from;
      if (end > from) {
        String quote = isQuote(text, from) ? text.substring(from, from + 1) : key.group(2);
        clean.append(text, copied, from).append(quote).append(MASK).append(quote);
        copied = end;
        from = end;
      }
    }
    return clean.append(text, copied, text.length()).toString();
  }

  private static int valueEnd(String text, int start) {
    if (isQuote(text, start)) {
      return quotedEnd(text, start);
    }
    Matcher end = BARE_END.matcher(text);
    return end.find(start) ? end.start() : text.length();
  }

  /** Past the closing quote; an escaped one is part of the value, and a cut-off value runs on. */
  private static int quotedEnd(String text, int start) {
    int at = start + 1;
    while (at < text.length()) {
      if (text.charAt(at) == text.charAt(start) && !isWord(text, at + 1)) {
        return at + 1;
      }
      at += text.charAt(at) == '\\' ? 2 : 1;
    }
    return text.length();
  }

  private static boolean isQuote(String text, int at) {
    return at < text.length() && (text.charAt(at) == '"' || text.charAt(at) == '\'');
  }

  private static boolean isWord(String text, int at) {
    return at < text.length() && Character.isLetterOrDigit(text.charAt(at));
  }

  private static boolean isRedacted(String key) {
    String last = key.substring(key.lastIndexOf('.') + 1);
    return REDACTED_KEY
        .matcher(last.replace("_", "").replace("-", "").toLowerCase(Locale.ROOT))
        .find();
  }
}
