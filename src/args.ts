import { stat } from "node:fs/promises";
import { resolve } from "node:path";

export interface ServerArgs {
  workspace: string;
  host: string;
  port: number;
}

function usage(): never {
  console.error(`Usage: office-automation [options] <workspace>

Options:
  -H, --host <host>    Listen host (default: 127.0.0.1)
  -p, --port <port>    Listen port (default: 3000)
  -h, --help           Show this help`);
  process.exit(1);
}

function parseNum(val: string, name: string): number {
  const n = Number(val);
  if (!Number.isFinite(n) || n < 0 || n > 65535) {
    console.error(`Error: invalid ${name}: ${val}`);
    process.exit(1);
  }
  return n;
}

export async function parseArgs(argv: string[]): Promise<ServerArgs> {
  let host = "127.0.0.1";
  let port = 3000;
  let workspace: string | undefined;

  const args = argv.slice(2);
  let i = 0;
  while (i < args.length) {
    const arg = args[i];
    switch (arg) {
      case "-H":
      case "--host":
        host = args[++i] ?? (console.error("Error: --host requires a value"), process.exit(1));
        break;
      case "-p":
      case "--port":
        port = parseNum(args[++i] ?? (console.error("Error: --port requires a value"), process.exit(1)), "port");
        break;
      case "-h":
      case "--help":
        usage();
      default:
        if (arg.startsWith("-")) {
          console.error(`Error: unknown option: ${arg}`);
          process.exit(1);
        }
        workspace = arg;
    }
    i++;
  }

  if (!workspace) {
    console.error("Error: workspace folder is required");
    usage();
  }

  const resolved = resolve(workspace);
  try {
    const s = await stat(resolved);
    if (!s.isDirectory()) {
      console.error(`Error: ${resolved} is not a directory`);
      process.exit(1);
    }
  } catch {
    console.error(`Error: cannot access ${resolved}`);
    process.exit(1);
  }

  return { workspace: resolved, host, port };
}
