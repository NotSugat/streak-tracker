#!/usr/bin/env node

const { main } = require("../src/cli");

Promise.resolve()
  .then(() => main())
  .catch((error) => {
    const message = error instanceof Error ? error.message : String(error);
    console.error(message);
    process.exit(1);
  });
