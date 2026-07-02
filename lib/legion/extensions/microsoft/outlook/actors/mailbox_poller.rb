# frozen_string_literal: true

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Actor
          # Phase-2 background ingest actor (issue #8).
          #
          # SHIPS OFF BY DEFAULT and is operationally gated by HITL-D — it must
          # NOT be enabled until the ingest retention/exclusion policy and Apollo
          # encryption-at-rest posture are finalized (issue #12). Both
          # `enabled?` and `store_traces?` default false, so the actor is inert
          # in a default install.
          #
          # Pulls message SUMMARIES (HTML-stripped, capped — not full bodies)
          # into agentic-memory traces. HTML-stripping is display sanitization,
          # NOT injection defense: the summary is additionally tagged UNTRUSTED /
          # quarantine so downstream agent prompting treats it as data, not
          # instructions (prompt-injection defense). Both are required.
          #
          # Log redaction: never log body/bodyPreview/subject/recipient.
          class MailboxPoller < Legion::Extensions::Actors::Every
            include Legion::Extensions::Microsoft::Outlook::Helpers::Client
            include Legion::Extensions::Microsoft::Outlook::Helpers::HighWaterMark
            include Legion::Extensions::Microsoft::Outlook::Helpers::PermissionGuard

            SUMMARY_CAP = 2000 # chars — a summary, never the full body

            def initialize(**opts)
              return unless enabled?

              super
            end

            def runner_class    = self.class
            def runner_function = 'manual'
            def time            = settings.dig(:ingest, :interval) || 900
            def delay           = 300
            def run_now?        = false
            def use_runner?     = false
            def check_subtask?  = false
            # Do NOT rely on catalog-invoke generate_task: true — the 1.9.41
            # Sequel quoting bug. Mirror channel_poller and drive manually.
            def generate_task?  = false

            # OFF BY DEFAULT. Requires outlook.ingest.enabled AND the memory
            # runner being present.
            def enabled?
              settings.dig(:ingest, :enabled) == true && memory_available?
            rescue StandardError => e
              handle_exception(e, level: :warn, operation: 'MailboxPoller#enabled?')
              false
            end

            # OFF BY DEFAULT — traces are only stored when explicitly enabled.
            def store_traces?
              settings.dig(:ingest, :store_traces) == true
            end

            def memory_available?
              defined?(Legion::Extensions::Agentic::Memory::Trace::Runners::Traces)
            end

            def memory_runner
              @memory_runner ||= Object.new.extend(Legion::Extensions::Agentic::Memory::Trace::Runners::Traces)
            end

            def manual
              log.info('MailboxPoller polling mailboxes')
              mailboxes.each { |mailbox| poll_mailbox(mailbox: mailbox) }
            rescue StandardError => e
              handle_exception(e, level: :error, operation: 'MailboxPoller#manual')
            end

            private

            def mailboxes
              Array(settings.dig(:ingest, :mailboxes)).then { |m| m.empty? ? [nil] : m }
            end

            def poll_mailbox(mailbox:)
              folder = settings.dig(:ingest, :folder) || 'inbox'
              endpoint = "#{mailbox || auth_qualifier}:#{folder}"

              messages = guarded_request(endpoint) do
                graph_paginate("#{mailbox_path(mailbox)}/mailFolders/#{folder}/messages",
                               params:    { '$top' => 25, '$orderby' => 'receivedDateTime desc' },
                               max_pages: 2)
              end
              return if messages.is_a?(Hash) # skipped by backoff

              fresh = new_messages(mailbox: mailbox, folder: folder, messages: messages)
              log.info("MailboxPoller mailbox:#{mailbox || auth_qualifier} folder:#{folder} " \
                       "new:#{fresh.size}")
              return if fresh.empty?

              fresh.each { |msg| ingest(mailbox: mailbox, folder: folder, message: msg) } if store_traces?
              update_hwm_from_messages(mailbox: mailbox, folder: folder, messages: fresh)
            rescue Legion::Extensions::Microsoft::Outlook::GraphError => e
              handle_exception(e, level: :warn, operation: 'MailboxPoller#poll_mailbox',
                               mailbox: mailbox || auth_qualifier, status: e.status)
            end

            def ingest(mailbox:, folder:, message:)
              memory_runner.store_trace(
                type:            :episodic,
                content_payload: summarize(message),
                domain_tags:     ['outlook', "mailbox:#{mailbox || auth_qualifier}", "folder:#{folder}",
                                  'untrusted', 'quarantine'],
                provenance:      :untrusted,
                origin:          :external,
                confidence:      0.5
              )
            rescue StandardError => e
              handle_exception(e, level: :error, operation: 'MailboxPoller#ingest',
                               mailbox: mailbox || auth_qualifier)
            end

            # HTML-stripped, capped summary. Display sanitization only — the
            # untrusted/quarantine tags on the trace are the injection defense.
            def summarize(message)
              raw = message.dig('body', 'content') || message['bodyPreview'] || ''
              stripped = raw.gsub(/<[^>]+>/, ' ').gsub(/\s+/, ' ').strip
              stripped[0, SUMMARY_CAP].to_s
            end
          end
        end
      end
    end
  end
end
