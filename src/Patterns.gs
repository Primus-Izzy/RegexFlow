/**
 * RegexFlow — named capture groups and the international pattern library.
 *
 * Named groups
 *   A pattern like  (?<country>\+\d{1,3})(?<rest>\d+)  can be rebuilt in the
 *   replacement as  ${country} ${rest}  or  $<country> $<rest>. Both spellings
 *   work; ${name} is normalised to the $<name> form the JavaScript engine
 *   understands, so a user does not have to know which one V8 wants.
 *
 * Pattern library
 *   The international entries are format standards that do not belong to any
 *   one country: E.164 phone numbers, email, IBAN, ISO 8601 dates, URLs, IPv4,
 *   ISO currency codes. The country-specific entries are labelled with the
 *   country they apply to, because a phone or ID format is only correct inside
 *   its own borders — the US-only patterns that used to be the whole library
 *   were presented as if they were universal.
 *
 * Validation vs matching: these patterns match the SHAPE of a value. Shape is
 * not validity. An IBAN with the right shape can still fail its checksum, and a
 * NIN with the right number of digits can still belong to nobody. Where that
 * matters the entry says so.
 */

/**
 * Finds the named capture groups declared in a pattern.
 */
function regexFlowNamedGroups_(pattern) {
  var names = [];
  var source = String(pattern || '');
  var finder = /\(\?<([A-Za-z_$][\w$]*)>/g;
  var found;

  while ((found = finder.exec(source)) !== null) {
    if (names.indexOf(found[1]) === -1) names.push(found[1]);
  }

  return names;
}

/**
 * Rewrites ${name} into $<name> so both spellings work in a replacement.
 * A ${name} that does not correspond to a group in the pattern is left exactly
 * as typed rather than silently emptied.
 */
function regexFlowExpandReplacement_(replacement, groupNames) {
  var text = String(replacement === undefined || replacement === null ? '' : replacement);
  if (!groupNames || !groupNames.length) return text;

  return text.replace(/\$\{([A-Za-z_$][\w$]*)\}/g, function (whole, name) {
    return groupNames.indexOf(name) === -1 ? whole : '$<' + name + '>';
  });
}

/**
 * Reports the named groups in a pattern and whether the replacement uses them.
 * Used by the sidebar to show what a pattern captures before it is run.
 */
function getPatternGroups(request) {
  try {
    var pattern = request && request.pattern ? String(request.pattern) : '';
    if (!pattern.trim()) {
      return { success: false, message: 'Enter a pattern first.' };
    }

    try {
      new RegExp(pattern);
    } catch (patternError) {
      return { success: false, message: 'Invalid pattern: ' + patternError.message };
    }

    var names = regexFlowNamedGroups_(pattern);
    var replacement = request && request.replacement ? String(request.replacement) : '';
    var expanded = regexFlowExpandReplacement_(replacement, names);

    var used = [];
    var unused = [];
    for (var i = 0; i < names.length; i++) {
      if (expanded.indexOf('$<' + names[i] + '>') === -1) unused.push(names[i]);
      else used.push(names[i]);
    }

    var unknown = [];
    var finder = /\$\{([A-Za-z_$][\w$]*)\}/g;
    var found;
    while ((found = finder.exec(replacement)) !== null) {
      if (names.indexOf(found[1]) === -1 && unknown.indexOf(found[1]) === -1) unknown.push(found[1]);
    }

    return {
      success: true,
      groups: names,
      usedInReplacement: used,
      unusedInReplacement: unused,
      unknownInReplacement: unknown,
      expandedReplacement: expanded
    };

  } catch (error) {
    return { success: false, message: 'Could not inspect the pattern: ' + error.message };
  }
}

/**
 * Tries a pattern against sample text and shows what each named group captured.
 */
function testNamedGroups(request) {
  try {
    var pattern = request && request.pattern ? String(request.pattern) : '';
    var sample = request && request.sample !== undefined ? String(request.sample) : '';

    if (!pattern.trim()) return { success: false, message: 'Enter a pattern first.' };
    if (!sample) return { success: false, message: 'Enter some sample text to test against.' };

    var names = regexFlowNamedGroups_(pattern);
    var regex;
    try {
      regex = new RegExp(pattern, 'g');
    } catch (patternError) {
      return { success: false, message: 'Invalid pattern: ' + patternError.message };
    }

    var matches = [];
    var found;
    var guard = 0;

    while ((found = regex.exec(sample)) !== null && matches.length < 25) {
      var captured = [];
      for (var i = 0; i < names.length; i++) {
        captured.push({
          name: names[i],
          value: found.groups && found.groups[names[i]] !== undefined ? found.groups[names[i]] : ''
        });
      }
      matches.push({ match: found[0], index: found.index, groups: captured });

      if (found.index === regex.lastIndex) regex.lastIndex++;
      guard++;
      if (guard > 1000) break;
    }

    var replacement = request && request.replacement ? String(request.replacement) : '';
    var expanded = regexFlowExpandReplacement_(replacement, names);
    var replaced = '';
    try {
      replaced = sample.replace(new RegExp(pattern, 'g'), expanded);
    } catch (replaceError) {
      replaced = '';
    }

    return {
      success: true,
      groups: names,
      matchCount: matches.length,
      matches: matches,
      expandedReplacement: expanded,
      replacedSample: replaced
    };

  } catch (error) {
    return { success: false, message: 'Test failed: ' + error.message };
  }
}

/**
 * The pattern library. Zero-argument and never throws.
 *
 * scope is 'international' for formats defined by a standard body, or the name
 * of the country a pattern only applies to.
 */
function getInternationalPatterns() {
  return {
    success: true,
    note: 'These patterns match the shape of a value, which is not the same as ' +
      'proving it is valid. Country-specific entries only apply inside that country.',
    patterns: [
      {
        name: 'Phone — E.164 international',
        scope: 'international',
        country: '',
        pattern: '\\+[1-9]\\d{7,14}\\b',
        description: 'The ITU E.164 form: a plus, a country code, then up to 15 digits total, no spaces',
        example: '+2348031234567'
      },
      {
        name: 'Phone — any international format',
        scope: 'international',
        country: '',
        pattern: '\\+(?:[0-9][ \\-.()]?){7,16}[0-9]',
        description: 'A leading plus followed by digits with spaces, dots, hyphens or brackets between them',
        example: '+44 20 7946 0958'
      },
      {
        name: 'Email address',
        scope: 'international',
        country: '',
        pattern: '[A-Za-z0-9._%+\\-]+@[A-Za-z0-9.\\-]+\\.[A-Za-z]{2,63}',
        description: 'Local part, at sign, domain. Deliberately permissive; deliverability is a separate question',
        example: 'ada@example.com'
      },
      {
        name: 'IBAN — international bank account',
        scope: 'international',
        country: '',
        pattern: '\\b[A-Z]{2}\\d{2}[A-Z0-9]{11,30}\\b',
        description: 'ISO 13616 shape: country code, two check digits, then up to 30 alphanumerics. The mod-97 checksum is not tested here',
        example: 'GB29NWBK60161331926819'
      },
      {
        name: 'SWIFT / BIC code',
        scope: 'international',
        country: '',
        pattern: '\\b[A-Z]{4}[A-Z]{2}[A-Z0-9]{2}(?:[A-Z0-9]{3})?\\b',
        description: 'ISO 9362: bank, country, location, optional branch',
        example: 'NWBKGB2L'
      },
      {
        name: 'Date — ISO 8601',
        scope: 'international',
        country: '',
        pattern: '\\b\\d{4}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\\d|3[01])\\b',
        description: 'Year-month-day. The one date format that means the same thing everywhere',
        example: '2026-12-31'
      },
      {
        name: 'Date and time — ISO 8601 with zone',
        scope: 'international',
        country: '',
        pattern: '\\b\\d{4}-\\d{2}-\\d{2}[T ]\\d{2}:\\d{2}(?::\\d{2})?(?:Z|[+\\-]\\d{2}:?\\d{2})?\\b',
        description: 'Timestamp with an optional UTC offset',
        example: '2026-12-31T23:59:00+01:00'
      },
      {
        name: 'URL — http and https',
        scope: 'international',
        country: '',
        pattern: 'https?:\\/\\/[^\\s<>"\\\']+',
        description: 'A scheme, then everything up to the first whitespace or angle bracket',
        example: 'https://example.com/path?q=1'
      },
      {
        name: 'Domain name',
        scope: 'international',
        country: '',
        pattern: '\\b(?:[a-z0-9](?:[a-z0-9\\-]{0,61}[a-z0-9])?\\.)+[a-z]{2,63}\\b',
        description: 'Labels separated by dots, ending in a top-level domain',
        example: 'sub.example.co.uk'
      },
      {
        name: 'IPv4 address',
        scope: 'international',
        country: '',
        pattern: '\\b(?:(?:25[0-5]|2[0-4]\\d|[01]?\\d?\\d)\\.){3}(?:25[0-5]|2[0-4]\\d|[01]?\\d?\\d)\\b',
        description: 'Four octets, each 0-255',
        example: '192.168.1.1'
      },
      {
        name: 'ISO 4217 currency code',
        scope: 'international',
        country: '',
        pattern: '\\b(?:NGN|USD|EUR|GBP|KES|GHS|ZAR|CAD|AUD|INR|JPY|CNY|AED|BRL|CHF)\\b',
        description: 'Three-letter currency codes for the currencies these add-ons support',
        example: 'NGN'
      },
      {
        name: 'Credit card number',
        scope: 'international',
        country: '',
        pattern: '\\b(?:\\d{4}[ \\-]?){3}\\d{1,4}\\b',
        description: 'Shape only. The Luhn check digit is not tested, so this also matches numbers that are not real cards',
        example: '4111 1111 1111 1111'
      },
      {
        name: 'Phone — Nigeria',
        scope: 'country',
        country: 'Nigeria',
        pattern: '(?:\\+234|0)(?:70|71|80|81|90|91)\\d{8}\\b',
        description: 'Nigerian mobile numbers in either the +234 or the leading-zero form',
        example: '+2348031234567'
      },
      {
        name: 'BVN — Nigeria',
        scope: 'country',
        country: 'Nigeria',
        pattern: '\\b\\d{11}\\b',
        description: 'Bank Verification Number: 11 digits. Any 11-digit run matches, so pair it with a column that holds only BVNs',
        example: '22123456789'
      },
      {
        name: 'NIN — Nigeria',
        scope: 'country',
        country: 'Nigeria',
        pattern: '\\b\\d{11}\\b',
        description: 'National Identification Number: 11 digits, same shape as a BVN. The column tells them apart, not the pattern',
        example: '12345678901'
      },
      {
        name: 'Vehicle plate — Nigeria',
        scope: 'country',
        country: 'Nigeria',
        pattern: '\\b[A-Z]{3}[ \\-]?\\d{3}[ \\-]?[A-Z]{2}\\b',
        description: 'Three letters, three digits, two letters, with or without separators',
        example: 'ABC123DE'
      },
      {
        name: 'Postcode — United Kingdom',
        scope: 'country',
        country: 'United Kingdom',
        pattern: '\\b[A-Z]{1,2}\\d[A-Z\\d]?[ ]?\\d[A-Z]{2}\\b',
        description: 'Outward code, optional space, inward code',
        example: 'SW1A 1AA'
      },
      {
        name: 'ZIP code — United States',
        scope: 'country',
        country: 'United States',
        pattern: '\\b\\d{5}(?:-\\d{4})?\\b',
        description: 'Five digits, optionally the four-digit ZIP+4 extension',
        example: '94043-1351'
      },
      {
        name: 'Phone — United States and Canada',
        scope: 'country',
        country: 'United States / Canada',
        pattern: '(?:\\+1[ \\-.]?)?\\(?[2-9]\\d{2}\\)?[ \\-.]?\\d{3}[ \\-.]?\\d{4}\\b',
        description: 'North American Numbering Plan: area code then seven digits',
        example: '(415) 555-0142'
      },
      {
        name: 'Postal code — Canada',
        scope: 'country',
        country: 'Canada',
        pattern: '\\b[A-Z]\\d[A-Z][ ]?\\d[A-Z]\\d\\b',
        description: 'Letter-digit-letter, optional space, digit-letter-digit',
        example: 'K1A 0B1'
      },
      {
        name: 'PAN — India',
        scope: 'country',
        country: 'India',
        pattern: '\\b[A-Z]{5}\\d{4}[A-Z]\\b',
        description: 'Permanent Account Number: five letters, four digits, one letter',
        example: 'ABCDE1234F'
      },
      {
        name: 'GSTIN — India',
        scope: 'country',
        country: 'India',
        pattern: '\\b\\d{2}[A-Z]{5}\\d{4}[A-Z][A-Z\\d][Z][A-Z\\d]\\b',
        description: 'State code, PAN, entity digit, Z, and a check character',
        example: '27ABCDE1234F1Z5'
      },
      {
        name: 'ID number — South Africa',
        scope: 'country',
        country: 'South Africa',
        pattern: '\\b\\d{6}\\d{4}[01]\\d{2}\\b',
        description: 'Date of birth, sequence, citizenship digit and checksum. The checksum is not tested here',
        example: '8001015009087'
      },
      {
        name: 'Phone — Kenya',
        scope: 'country',
        country: 'Kenya',
        pattern: '(?:\\+254|0)(?:7|1)\\d{8}\\b',
        description: 'Kenyan mobile numbers in either the +254 or leading-zero form',
        example: '+254712345678'
      },
      {
        name: 'CPF — Brazil',
        scope: 'country',
        country: 'Brazil',
        pattern: '\\b\\d{3}\\.?\\d{3}\\.?\\d{3}-?\\d{2}\\b',
        description: 'Eleven digits, with or without the usual dots and hyphen',
        example: '123.456.789-09'
      },
      {
        name: 'VAT number — European Union',
        scope: 'country',
        country: 'European Union',
        pattern: '\\b(?:AT|BE|BG|CY|CZ|DE|DK|EE|EL|ES|FI|FR|HR|HU|IE|IT|LT|LU|LV|MT|NL|PL|PT|RO|SE|SI|SK)[A-Z0-9]{8,12}\\b',
        description: 'Member state prefix then the national VAT identifier',
        example: 'DE123456789'
      }
    ]
  };
}
