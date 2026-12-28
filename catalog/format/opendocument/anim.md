# anim: OpenDocument

`urn:oasis:names:tc:opendocument:xmlns:animation:1.0`

12 elements with 248 attributes. Full detail (types and values of the attributes): [anim.json](anim.json)

### anim:animate

- Specification: §15.2.2
- Attributes: `anim:formula`, `anim:sub-item`, `smil:accelerate`, `smil:accumulate`, `smil:additive`, `smil:attributeName`!, `smil:autoReverse`, `smil:begin`, `smil:by`, `smil:calcMode`, `smil:decelerate`, `smil:dur`, `smil:end`, `smil:fill`, `smil:fillDefault`, `smil:from`, `smil:keySplines`, `smil:keyTimes`, `smil:repeatCount`, `smil:repeatDur`, `smil:restart`, `smil:restartDefault`, `smil:targetElement`, `smil:to`, `smil:values`
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

### anim:animateColor

- Specification: §15.2.6
- Attributes: `anim:color-interpolation`, `anim:color-interpolation-direction`, `anim:formula`, `anim:sub-item`, `smil:accelerate`, `smil:accumulate`, `smil:additive`, `smil:attributeName`!, `smil:autoReverse`, `smil:begin`, `smil:by`, `smil:calcMode`, `smil:decelerate`, `smil:dur`, `smil:end`, `smil:fill`, `smil:fillDefault`, `smil:from`, `smil:keySplines`, `smil:keyTimes`, `smil:repeatCount`, `smil:repeatDur`, `smil:restart`, `smil:restartDefault`, `smil:targetElement`, `smil:to`, `smil:values`
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

### anim:animateMotion

- Specification: §15.2.5
- Attributes: `anim:formula`, `anim:sub-item`, `smil:accelerate`, `smil:accumulate`, `smil:additive`, `smil:attributeName`!, `smil:autoReverse`, `smil:begin`, `smil:by`, `smil:calcMode`, `smil:decelerate`, `smil:dur`, `smil:end`, `smil:fill`, `smil:fillDefault`, `smil:from`, `smil:keySplines`, `smil:keyTimes`, `smil:repeatCount`, `smil:repeatDur`, `smil:restart`, `smil:restartDefault`, `smil:targetElement`, `smil:to`, `smil:values`, `svg:origin`, `svg:path`
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

### anim:animateTransform

- Specification: §15.2.3
- Attributes: `anim:formula`, `anim:sub-item`, `smil:accelerate`, `smil:accumulate`, `smil:additive`, `smil:attributeName`!, `smil:autoReverse`, `smil:begin`, `smil:by`, `smil:decelerate`, `smil:dur`, `smil:end`, `smil:fill`, `smil:fillDefault`, `smil:from`, `smil:repeatCount`, `smil:repeatDur`, `smil:restart`, `smil:restartDefault`, `smil:targetElement`, `smil:to`, `smil:values`, `svg:type`!
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

### anim:audio

- Specification: §15.5
- Attributes: `anim:audio-level`, `anim:id`, `presentation:group-id`, `presentation:master-element`, `presentation:node-type`, `presentation:preset-class`, `presentation:preset-id`, `presentation:preset-sub-type`, `smil:begin`, `smil:dur`, `smil:end`, `smil:fill`, `smil:fillDefault`, `smil:repeatCount`, `smil:repeatDur`, `smil:restart`, `smil:restartDefault`, `xlink:href`, `xml:id`
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

### anim:command

- Specification: §15.6.1
- Attributes: `anim:command`!, `anim:id`, `anim:sub-item`, `presentation:group-id`, `presentation:master-element`, `presentation:node-type`, `presentation:preset-class`, `presentation:preset-id`, `presentation:preset-sub-type`, `smil:begin`, `smil:end`, `smil:targetElement`, `xml:id`
- Children: `anim:param`
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

### anim:iterate

- Specification: §15.4.4
- Attributes: `anim:id`, `anim:iterate-interval`, `anim:iterate-type`, `anim:sub-item`, `presentation:group-id`, `presentation:master-element`, `presentation:node-type`, `presentation:preset-class`, `presentation:preset-id`, `presentation:preset-sub-type`, `smil:accelerate`, `smil:autoReverse`, `smil:begin`, `smil:decelerate`, `smil:dur`, `smil:end`, `smil:endsync`, `smil:fill`, `smil:fillDefault`, `smil:repeatCount`, `smil:repeatDur`, `smil:restart`, `smil:restartDefault`, `smil:targetElement`, `xml:id`
- Children: `anim:animate`, `anim:animateColor`, `anim:animateMotion`, `anim:animateTransform`, `anim:audio`, `anim:command`, `anim:iterate`, `anim:par`, `anim:seq`, `anim:set`, `anim:transitionFilter`
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

### anim:par

- Specification: §15.4.2
- Attributes: `anim:id`, `presentation:group-id`, `presentation:master-element`, `presentation:node-type`, `presentation:preset-class`, `presentation:preset-id`, `presentation:preset-sub-type`, `smil:accelerate`, `smil:autoReverse`, `smil:begin`, `smil:decelerate`, `smil:dur`, `smil:end`, `smil:endsync`, `smil:fill`, `smil:fillDefault`, `smil:repeatCount`, `smil:repeatDur`, `smil:restart`, `smil:restartDefault`, `xml:id`
- Children: `anim:animate`, `anim:animateColor`, `anim:animateMotion`, `anim:animateTransform`, `anim:audio`, `anim:command`, `anim:iterate`, `anim:par`, `anim:seq`, `anim:set`, `anim:transitionFilter`
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

### anim:param

- Specification: §15.6.2
- Attributes: `anim:name`!, `anim:value`!
- Parents: `anim:command`

### anim:seq

- Specification: §15.4.3
- Attributes: `anim:id`, `presentation:group-id`, `presentation:master-element`, `presentation:node-type`, `presentation:preset-class`, `presentation:preset-id`, `presentation:preset-sub-type`, `smil:accelerate`, `smil:autoReverse`, `smil:begin`, `smil:decelerate`, `smil:dur`, `smil:end`, `smil:endsync`, `smil:fill`, `smil:fillDefault`, `smil:repeatCount`, `smil:repeatDur`, `smil:restart`, `smil:restartDefault`, `xml:id`
- Children: `anim:animate`, `anim:animateColor`, `anim:animateMotion`, `anim:animateTransform`, `anim:audio`, `anim:command`, `anim:iterate`, `anim:par`, `anim:seq`, `anim:set`, `anim:transitionFilter`
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

### anim:set

- Specification: §15.2.4
- Attributes: `anim:sub-item`, `smil:accelerate`, `smil:accumulate`, `smil:additive`, `smil:attributeName`!, `smil:autoReverse`, `smil:begin`, `smil:decelerate`, `smil:dur`, `smil:end`, `smil:fill`, `smil:fillDefault`, `smil:repeatCount`, `smil:repeatDur`, `smil:restart`, `smil:restartDefault`, `smil:targetElement`, `smil:to`
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

### anim:transitionFilter

- Specification: §15.2.7
- Attributes: `anim:formula`, `anim:sub-item`, `smil:accelerate`, `smil:accumulate`, `smil:additive`, `smil:autoReverse`, `smil:begin`, `smil:by`, `smil:calcMode`, `smil:decelerate`, `smil:direction`, `smil:dur`, `smil:end`, `smil:fadeColor`, `smil:fill`, `smil:fillDefault`, `smil:from`, `smil:mode`, `smil:repeatCount`, `smil:repeatDur`, `smil:restart`, `smil:restartDefault`, `smil:subtype`, `smil:targetElement`, `smil:to`, `smil:type`!, `smil:values`
- Parents: `anim:iterate`, `anim:par`, `anim:seq`, `draw:page`, `style:master-page`

`!` marks required attributes.
