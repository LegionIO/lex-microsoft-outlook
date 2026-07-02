# frozen_string_literal: true

require 'json'

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Helpers
          # Cache-backed high-water-mark for the mailbox poller (issue #8).
          #
          # Keyed `outlook:hwm:<mailbox>:<folder>` on the max receivedDateTime
          # seen. Unlike the Teams channel_poller's in-memory `@channel_hwm = {}`
          # map (lost on restart → re-ingest), this persists via Legion::Cache
          # (TTL) with a fallback hash, and can be persisted to / restored from
          # agentic-memory traces so it survives a daemon restart.
          module HighWaterMark
            HWM_TTL = 86_400 # 24 hours

            def hwm_key(mailbox:, folder:)
              "outlook:hwm:#{mailbox}:#{folder}"
            end

            def get_hwm(mailbox:, folder:)
              key = hwm_key(mailbox: mailbox, folder: folder)
              if cache_available?
                cache_get(key)
              else
                hwm_fallback[key]
              end
            end

            def set_hwm(mailbox:, folder:, timestamp:)
              key = hwm_key(mailbox: mailbox, folder: folder)
              if cache_available?
                cache_set(key, timestamp, ttl: HWM_TTL)
              else
                hwm_fallback[key] = timestamp
              end
            end

            # Messages strictly newer than the stored HWM (by receivedDateTime).
            def new_messages(mailbox:, folder:, messages:)
              hwm = get_hwm(mailbox: mailbox, folder: folder)
              return messages if hwm.nil?

              messages.select { |m| received_at(m).to_s > hwm.to_s }
            end

            def update_hwm_from_messages(mailbox:, folder:, messages:)
              return if messages.empty?

              latest = messages.filter_map { |m| received_at(m) }.max
              set_hwm(mailbox: mailbox, folder: folder, timestamp: latest) if latest
            end

            # Persist all fallback HWMs to a procedural trace so an in-memory
            # (no-cache) poller still survives a restart.
            def persist_hwm_as_trace
              return if hwm_fallback.empty?

              memory_runner.store_trace(
                type:            :procedural,
                content_payload: ::JSON.dump(hwm_fallback),
                domain_tags:     %w[outlook hwm],
                confidence:      1.0,
                origin:          :direct_experience
              )
            end

            def restore_hwm_from_traces
              traces = memory_runner.retrieve_by_domain(domain_tag: 'outlook', min_strength: 0.0, limit: 500)
              return unless traces.is_a?(Array)

              traces.select { |t| t[:trace_type] == :procedural && t[:domain_tags]&.include?('hwm') }.each do |trace|
                data = ::JSON.parse(trace[:content_payload])
                next unless data.is_a?(Hash)

                data.each { |k, v| hwm_fallback[k] = v }
              end
            rescue StandardError => e
              handle_exception(e, level: :warn, operation: 'HighWaterMark#restore_hwm_from_traces')
            end

            def memory_runner
              @memory_runner ||= Object.new.extend(Legion::Extensions::Agentic::Memory::Trace::Runners::Traces)
            end

            private

            def received_at(message)
              message['receivedDateTime'] || message[:receivedDateTime]
            end

            def hwm_fallback
              @hwm_fallback ||= {}
            end

            def cache_available?
              defined?(Legion::Cache) &&
                Legion::Cache.respond_to?(:connected?) &&
                cache_connected?
            end
          end
        end
      end
    end
  end
end
