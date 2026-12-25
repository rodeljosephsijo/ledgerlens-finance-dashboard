import fs from 'node:fs';
import mongoose from 'mongoose';
import { config } from './config.js';

let memoryServer = null;

export async function connectDB(overrideUri) {
  if (mongoose.connection.readyState === 1) {
    return mongoose.connection;
  }

  const uri = overrideUri ?? config.mongoUri;
  if (uri) {
    await mongoose.connect(uri, { serverSelectionTimeoutMS: 8000 });
    return mongoose.connection;
  }

  // Zero-config fallback: spin up a real mongod via mongodb-memory-server.
  const { MongoMemoryServer } = await import('mongodb-memory-server');
  const opts = {
    instance: {
      dbName: 'ledgerlens',
    },
  };
  if (config.usePersistentMemoryDb && process.env.NODE_ENV !== 'test' && config.nodeEnv !== 'test') {
    fs.mkdirSync(config.memoryDbPath, { recursive: true });
    opts.instance.dbPath = config.memoryDbPath;
    opts.instance.storageEngine = 'wiredTiger';
  }
  memoryServer = await MongoMemoryServer.create(opts);
  const memUri = memoryServer.getUri('ledgerlens');
  await mongoose.connect(memUri);
  return mongoose.connection;
}

export async function disconnectDB() {
  if (mongoose.connection.readyState !== 0) {
    await mongoose.disconnect();
  }
  if (memoryServer) {
    await memoryServer.stop();
    memoryServer = null;
  }
}

export function isUsingEmbeddedDb() {
  return Boolean(memoryServer);
}
