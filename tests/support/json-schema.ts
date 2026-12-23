import { Agent } from "../../src";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/** One block type's node in the published JSON Schema. */
export function blockSchema(type: string, schema: Any = Agent.jsonSchema()): Any {
  return schema.$defs.block.oneOf.find((block: Any) => block.properties.type.const === type);
}
