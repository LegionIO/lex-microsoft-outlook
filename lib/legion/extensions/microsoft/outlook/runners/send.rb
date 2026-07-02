# frozen_string_literal: true

require 'legion/extensions/microsoft/outlook/helpers/client'

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Runners
          # Outbound mail runner.
          #
          # Reports success ONLY when Graph actually accepted the message
          # (issue #5). Graph sendMail returns HTTP 202 Accepted on success, so
          # the 202-inclusive handle_graph_response is authoritative:
          #   - false-failure guard: 202 is treated as success (copying the
          #     Teams helper verbatim would raise on 202 and lose a real send).
          #   - false-success guard: routing through graph_post means a 4xx/5xx
          #     raises — we never return `{ result: response.body }` off a bare
          #     connection and never report success on a failed send.
          #
          # Log redaction: never log subject, body, recipients, or content —
          # only a result flag and mailbox:<owner>.
          module Send
            extend Legion::Extensions::Definitions
            include Legion::Extensions::Microsoft::Outlook::Helpers::Client
            include Legion::Extensions::Helpers::Lex if Legion::Extensions.const_defined?(:Helpers, false) &&
                                                        Legion::Extensions::Helpers.const_defined?(:Lex, false)

            def self.trigger_words
              %w[send sendmail compose reply]
            end

            definition :send_mail,
                       desc:         'Send mail on the operator behalf via Microsoft Graph (202-inclusive success)',
                       mcp_prefix:   'outlook.send_mail',
                       mcp_category: 'outlook_mail',
                       mcp_tier:     :elevated,
                       idempotent:   false,
                       inputs:       { properties: { to:                 { type: 'array' },
                                                     subject:            { type: 'string' },
                                                     body:               { type: 'string' },
                                                     content_type:       { type: 'string' },
                                                     save_to_sent_items: { type: 'boolean' },
                                                     mailbox:            { type: 'string' } },
                                       required:   %w[to subject body] }

            def send_mail(to:, subject:, body:, content_type: 'Text',
                          save_to_sent_items: true, mailbox: nil, **)
              payload = {
                message:         {
                  subject:      subject,
                  body:         { contentType: content_type, content: body },
                  toRecipients: Array(to).map { |addr| { emailAddress: { address: addr } } }
                },
                saveToSentItems: save_to_sent_items
              }

              # graph_post raises GraphError on any non-success (401/403/4xx/5xx);
              # a 202/200/201/204 returns without raising → genuine success.
              graph_post("#{mailbox_path(mailbox)}/sendMail", body: payload)
              log.info("send_mail: accepted recipients:#{Array(to).size} " \
                       "mailbox:#{mailbox || auth_qualifier}")
              { result: { success: true } }
            end
          end
        end
      end
    end
  end
end
