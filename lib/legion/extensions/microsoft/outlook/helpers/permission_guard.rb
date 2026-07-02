# frozen_string_literal: true

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Helpers
          # Per-endpoint 403 backoff (issue #8).
          #
          # App-only mail across many mailboxes hits per-mailbox 403s until an
          # Exchange application access policy exists (HITL-B). Without backoff
          # the poller re-requests denied mailboxes every interval. This tracks
          # consecutive denials per endpoint and applies an exponential backoff
          # so a denied mailbox is skipped until its retry window elapses.
          module PermissionGuard
            BACKOFF_SCHEDULE = [60, 300, 1800, 7200, 28_800].freeze

            def permission_denied?(endpoint)
              denial = permission_denials[endpoint]
              return false unless denial

              Time.now.utc < denial[:retry_after]
            end

            def record_denial(endpoint, error_message = nil)
              denial = permission_denials[endpoint] || { count: 0 }
              denial[:count] += 1
              backoff = BACKOFF_SCHEDULE.fetch(denial[:count] - 1, BACKOFF_SCHEDULE.last)
              denial[:retry_after] = Time.now.utc + backoff
              permission_denials[endpoint] = denial
              log.warn("Graph permission denied for #{endpoint}: #{error_message}. " \
                       "Retry in #{backoff}s (attempt #{denial[:count]})")
            end

            def denial_info(endpoint)
              permission_denials[endpoint]
            end

            def reset_denials!
              @permission_denials = {}
            end

            # Skip the endpoint while its backoff window is open; otherwise run
            # the block. A GraphError with status 403 records a denial and
            # re-raises so the caller can move on to the next mailbox.
            def guarded_request(endpoint)
              return { skipped: true, endpoint: endpoint, reason: :permission_denied } if permission_denied?(endpoint)

              yield
            rescue Legion::Extensions::Microsoft::Outlook::GraphError => e
              record_denial(endpoint, e.message) if e.status == 403
              raise
            end

            private

            def permission_denials
              @permission_denials ||= {}
            end
          end
        end
      end
    end
  end
end
