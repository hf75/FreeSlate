# number: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0`

27 elements with 132 attributes. Full detail (types and values of the attributes): [number.json](number.json)

### number:am-pm

- Specification: §16.29.23
- Parents: `number:date-style`, `number:time-style`

### number:boolean

- Specification: §16.29.25
- Parents: `number:boolean-style`

### number:boolean-style

- Specification: §16.29.24
- Attributes: `number:country`, `number:language`, `number:rfc-language-tag`, `number:script`, `number:title`, `number:transliteration-country`, `number:transliteration-format`, `number:transliteration-language`, `number:transliteration-style`, `style:display-name`, `style:name`!, `style:volatile`
- Children: `number:boolean`, `number:text`, `style:map`, `style:text-properties`
- Parents: `office:automatic-styles`, `office:styles`

### number:currency-style

- Specification: §16.29.8
- Attributes: `number:automatic-order`, `number:country`, `number:language`, `number:rfc-language-tag`, `number:script`, `number:title`, `number:transliteration-country`, `number:transliteration-format`, `number:transliteration-language`, `number:transliteration-style`, `style:display-name`, `style:name`!, `style:volatile`
- Children: `number:currency-symbol`, `number:fill-character`, `number:number`, `number:text`, `style:map`, `style:text-properties`
- Parents: `office:automatic-styles`, `office:styles`

### number:currency-symbol

- Specification: §16.29.9
- Attributes: `number:country`, `number:language`, `number:rfc-language-tag`, `number:script`
- Parents: `number:currency-style`
- Holds text

### number:date-style

- Specification: §16.29.11
- Attributes: `number:automatic-order`, `number:country`, `number:format-source`, `number:language`, `number:rfc-language-tag`, `number:script`, `number:title`, `number:transliteration-country`, `number:transliteration-format`, `number:transliteration-language`, `number:transliteration-style`, `style:display-name`, `style:name`!, `style:volatile`
- Children: `number:am-pm`, `number:day`, `number:day-of-week`, `number:era`, `number:fill-character`, `number:hours`, `number:minutes`, `number:month`, `number:quarter`, `number:seconds`, `number:text`, `number:week-of-year`, `number:year`, `style:map`, `style:text-properties`
- Parents: `office:automatic-styles`, `office:styles`

### number:day

- Specification: §16.29.12
- Attributes: `number:calendar`, `number:style`
- Parents: `number:date-style`

### number:day-of-week

- Specification: §16.29.16
- Attributes: `number:calendar`, `number:style`
- Parents: `number:date-style`

### number:embedded-text

- Specification: §16.29.4
- Attributes: `number:position`!
- Parents: `number:number`
- Holds text

### number:era

- Specification: §16.29.15
- Attributes: `number:calendar`, `number:style`
- Parents: `number:date-style`

### number:fill-character

- Specification: §16.29.5
- Parents: `number:currency-style`, `number:date-style`, `number:number-style`, `number:percentage-style`, `number:text-style`, `number:time-style`
- Holds text

### number:fraction

- Specification: §16.29.7
- Attributes: `number:denominator-value`, `number:grouping`, `number:max-denominator-value`, `number:min-denominator-digits`, `number:min-integer-digits`, `number:min-numerator-digits`
- Parents: `number:number-style`

### number:hours

- Specification: §16.29.20
- Attributes: `number:style`
- Parents: `number:date-style`, `number:time-style`

### number:minutes

- Specification: §16.29.21
- Attributes: `number:style`
- Parents: `number:date-style`, `number:time-style`

### number:month

- Specification: §16.29.13
- Attributes: `number:calendar`, `number:possessive-form`, `number:style`, `number:textual`
- Parents: `number:date-style`

### number:number

- Specification: §16.29.3
- Attributes: `number:decimal-places`, `number:decimal-replacement`, `number:display-factor`, `number:grouping`, `number:min-decimal-places`, `number:min-integer-digits`
- Children: `number:embedded-text`
- Parents: `number:currency-style`, `number:number-style`, `number:percentage-style`

### number:number-style

- Specification: §16.29.2
- Attributes: `number:country`, `number:language`, `number:rfc-language-tag`, `number:script`, `number:title`, `number:transliteration-country`, `number:transliteration-format`, `number:transliteration-language`, `number:transliteration-style`, `style:display-name`, `style:name`!, `style:volatile`
- Children: `number:fill-character`, `number:fraction`, `number:number`, `number:scientific-number`, `number:text`, `style:map`, `style:text-properties`
- Parents: `office:automatic-styles`, `office:styles`

### number:percentage-style

- Specification: §16.29.10
- Attributes: `number:country`, `number:language`, `number:rfc-language-tag`, `number:script`, `number:title`, `number:transliteration-country`, `number:transliteration-format`, `number:transliteration-language`, `number:transliteration-style`, `style:display-name`, `style:name`!, `style:volatile`
- Children: `number:fill-character`, `number:number`, `number:text`, `style:map`, `style:text-properties`
- Parents: `office:automatic-styles`, `office:styles`

### number:quarter

- Specification: §16.29.18
- Attributes: `number:calendar`, `number:style`
- Parents: `number:date-style`

### number:scientific-number

- Specification: §16.29.6
- Attributes: `number:decimal-places`, `number:exponent-interval`, `number:forced-exponent-sign`, `number:grouping`, `number:min-decimal-places`, `number:min-exponent-digits`, `number:min-integer-digits`
- Parents: `number:number-style`

### number:seconds

- Specification: §16.29.22
- Attributes: `number:decimal-places`, `number:style`
- Parents: `number:date-style`, `number:time-style`

### number:text

- Specification: §16.29.27
- Parents: `number:boolean-style`, `number:currency-style`, `number:date-style`, `number:number-style`, `number:percentage-style`, `number:text-style`, `number:time-style`
- Holds text

### number:text-content

- Specification: §16.29.28
- Parents: `number:text-style`

### number:text-style

- Specification: §16.29.26
- Attributes: `number:country`, `number:language`, `number:rfc-language-tag`, `number:script`, `number:title`, `number:transliteration-country`, `number:transliteration-format`, `number:transliteration-language`, `number:transliteration-style`, `style:display-name`, `style:name`!, `style:volatile`
- Children: `number:fill-character`, `number:text`, `number:text-content`, `style:map`, `style:text-properties`
- Parents: `office:automatic-styles`, `office:styles`

### number:time-style

- Specification: §16.29.19
- Attributes: `number:country`, `number:format-source`, `number:language`, `number:rfc-language-tag`, `number:script`, `number:title`, `number:transliteration-country`, `number:transliteration-format`, `number:transliteration-language`, `number:transliteration-style`, `number:truncate-on-overflow`, `style:display-name`, `style:name`!, `style:volatile`
- Children: `number:am-pm`, `number:fill-character`, `number:hours`, `number:minutes`, `number:seconds`, `number:text`, `style:map`, `style:text-properties`
- Parents: `office:automatic-styles`, `office:styles`

### number:week-of-year

- Specification: §16.29.17
- Attributes: `number:calendar`
- Parents: `number:date-style`

### number:year

- Specification: §16.29.14
- Attributes: `number:calendar`, `number:style`
- Parents: `number:date-style`

`!` marks required attributes.
