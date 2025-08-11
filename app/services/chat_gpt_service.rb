# app/services/chat_gpt_service.rb
require "openai"

class ChatGptService
  def initialize
    @client = OpenAI::Client.new(api_key: ENV.fetch("OPENAI_KEY"))
  end

    def chat(prompt)
    response = @client.chat.completions.create(
        model:       "gpt-4",
        messages: [
        { role: "system", content: "You are a helpful assistant. 日本語で答せよ。" },
        { role: "user",   content: prompt }
        ],
        temperature: 0.7,
        max_tokens:  300
    )
    response.choices.first.message.content
    end
end
