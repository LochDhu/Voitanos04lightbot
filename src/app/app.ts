import { App } from "@microsoft/teams.apps";
import { ChatPrompt, Message } from "@microsoft/teams.ai";
import { LocalStorage, ConsoleLogger } from "@microsoft/teams.common";
import { OpenAIChatModel } from "@microsoft/teams.openai";
import { MessageActivity, TokenCredentials } from "@microsoft/teams.api";
import { ManagedIdentityCredential } from "@azure/identity";
import { DevtoolsPlugin } from "@microsoft/teams.dev";
import * as fs from 'fs';
import * as path from 'path';
import config from "../config";

interface IMessageFeedback {
  feedback?: string;
  messageId: string;
  reaction: 'like' | 'dislike';
}

interface IStorageState {
  feedback: IMessageFeedback[];
  messages: Message[];
}

// Create storage for conversation history
const storage = new LocalStorage<IStorageState>();

// Load instructions from file on initialization
function loadInstructions(): string {
  const instructionsFilePath = path.join(__dirname, "instructions.txt");
  return fs.readFileSync(instructionsFilePath, 'utf-8').trim();
}

// Load instructions once at startup
const instructions = loadInstructions();

const createTokenFactory = () => {
  return async (scope: string | string[], tenantId?: string): Promise<string> => {
    const managedIdentityCredential = new ManagedIdentityCredential({
      clientId: process.env.CLIENT_ID,
    });
    const scopes = Array.isArray(scope) ? scope : [scope];
    const tokenResponse = await managedIdentityCredential.getToken(scopes, {
      tenantId: tenantId,
    });

    return tokenResponse.token;
  };
};

// Configure authentication using TokenCredentials
const tokenCredentials: TokenCredentials = {
  clientId: process.env.CLIENT_ID || "",
  token: createTokenFactory(),
};

const credentialOptions = config.MicrosoftAppType === "UserAssignedMsi" ? { ...tokenCredentials } : undefined;

// Create the app with storage
const app = new App({
  ...credentialOptions,
  storage,
  logger: new ConsoleLogger('LightBot', { level: 'debug' }),
  plugins: [new DevtoolsPlugin()]
});

// Handle incoming messages
app.on("message", async ({ send, stream, activity }) => {
  // Get conversation history
  const conversationKey = '${activity.conversation.id}/${activity.from.id}';
  let state = storage.get(conversationKey);

  if (!state) {
    state = { feedback: [], messages: [] };
    storage.set(conversationKey, state);
  }

  // add command to view history
  if (activity.text === '/history') {
    if (state.messages?.length === 0) {
      await send(new MessageActivity('No previous messages. . .start talking to me!'));
      return;
    }

    // convert to string
    const newLine = String.fromCharCode(10);
    const allHistory = state.messages.map((message) =>
      `- **${message.role}**: ${JSON.stringify(message.content)}`).join(newLine);

    await send(new MessageActivity(`Message history:${newLine}${allHistory}`));
    return;
  }

  if (activity.text === '/feedback') {
    // if none provided. . .
    if (state.feedback?.length === 0) {
      await send(new MessageActivity('No feedback recorded.'));
      return;
    }

    // convert feedback to string
    const newline = String.fromCharCode(10);
    const allFeedback = state.feedback.map((item) =>
      `- ${(item.reaction === 'like') ? "M" : "N"}${item.feedback ? `: "${item.feedback}"` : ''}`).join(newline);

    await send(new MessageActivity('Feedback history:${newline}${allFeedback}'));
    return;
  }

  try {
    const prompt = new ChatPrompt({
      messages: storage.get(conversationKey)?.messages,
      instructions,
      logger: app.log.child('prompt'),
      model: new OpenAIChatModel({
        model: config.azureOpenAIDeploymentName,
        apiKey: config.azureOpenAIKey,
        endpoint: config.azureOpenAIEndpoint,
        apiVersion: "2024-10-21",
        logger: app.log.child('model')
      })
    })

    if (activity.conversation.isGroup) {
      // If the conversation is a group chat, we need to send the final response back to the group chat.
      const response = await prompt.send(activity.text);
      const responseActivity = new MessageActivity(response.content).addAiGenerated().addFeedback();
      await send(responseActivity);
    } else {
      await prompt.send(activity.text, { onChunk: (chunk) => { stream.emit(chunk); }, });
      // We wrap the final response with an AI Generated indicator
      stream.emit(new MessageActivity().addAiGenerated().addFeedback());
    }

    // add the exchange with the LLM to the message history
    const promptMessages = await prompt.messages.values();
    state.messages = state.messages.concat(promptMessages);

    storage.set(conversationKey, state);
  } catch(error) {
    console.error(error);
    await send("The agent encountered an error or bug.");
    await send("To continue to run this agent, please fix the agent source code.");
  }
});

app.on('message.submit.feedback', async({ activity }) => {
  // add custom feedback process logic here
  app.log.debug('message.submit.feedback', activity);

  const conversationKey = `${activity.conversation.id}/${activity.from.id}`;
  let state = storage.get(conversationKey);

  state.feedback.push({
    messageId: activity.replyToId || activity.id,
    reaction: activity.value.actionValue.reaction,
    feedback: activity.value.actionValue.feedback
  });

  storage.set(conversationKey, state);

  // console.log("Your feedback is " + JSON.stringify(Activity.value));
  return { status: 200 }
});

export default app;
