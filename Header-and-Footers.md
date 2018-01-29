Creating Headers and footers is simple. Access the `Header` and `Footer` by doing so like this:

```ts
doc.Header;
doc.Footer;
```

You can call the same methods as you would with a `File`:

```ts
doc.Header.createImage("./demo/images/pizza.gif");
doc.Footer.createImage("./demo/images/pizza.gif");
```

Even add images:

```ts
doc.Header.createParagraph("Header text");
doc.Footer.createParagraph("Footer text");
```

Refer to `demo8.js` for more information