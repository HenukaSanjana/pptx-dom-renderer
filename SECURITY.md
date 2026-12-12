# Security

pptx-dom-renderer draws files that come from other people, so security
problems matter. Thank you for taking the time to report one.

## Reporting a problem

Please **do not open a public issue** for a security problem. Report it
privately instead:

1. Go to the project's
   [Security tab](https://github.com/HenukaSanjana/pptx-dom-renderer/security).
2. Click **Report a vulnerability**.
3. Describe the problem and how to reproduce it. A small `.pptx` that shows
   it helps most.

Only you and the maintainer can see the report. Once the problem is fixed, it
can be published as an advisory, with credit to you if you'd like.

## What counts

Anything that lets a `.pptx` file do more than show its slides, for example:

- running script, or adding event handlers, in the page that shows it;
- reaching the network: loading a picture, font, style or page from outside
  the file;
- putting a working `href` (or any other way to leave the page) on a link;
- getting past `cleanSlideMarkup`, or changing the page outside the slide's
  shadow root;
- freezing or crashing the page with a small file.

A slide that draws wrong is not a security problem: please
[open an issue](https://github.com/HenukaSanjana/pptx-dom-renderer/issues)
for that.

## Supported versions

Only the latest version receives fixes.

## What to expect

This project is maintained by one person in their own time. Please allow up
to two weeks for a first reply; a fix depends on how serious and how complex
the problem is. Please give a reasonable time for a fix before sharing details
publicly.
