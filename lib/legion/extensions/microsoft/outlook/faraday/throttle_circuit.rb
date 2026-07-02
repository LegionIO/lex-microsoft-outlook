# frozen_string_literal: true

require 'faraday'

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Faraday
          # Faraday middleware: circuit-breaker for Graph API throttling.
          #
          # Counts consecutive 429 responses. Once the threshold is reached the
          # circuit opens and all requests fail fast with ThrottleCircuitOpenError
          # for RESET_WINDOW seconds before the count is reset and requests are
          # allowed through again.
          class ThrottleCircuit < ::Faraday::Middleware
            THRESHOLD    = 5
            RESET_WINDOW = 60 # seconds

            class ThrottleCircuitOpenError < StandardError
            end

            def initialize(app, threshold: THRESHOLD, reset_window: RESET_WINDOW)
              super(app)
              @threshold    = threshold
              @reset_window = reset_window
              @count        = 0
              @opened_at    = nil
              @mutex        = Mutex.new
            end

            def call(env)
              @mutex.synchronize { check_circuit! }

              response = @app.call(env)

              @mutex.synchronize do
                if response.status == 429
                  @count += 1
                  @opened_at = Time.now if @count >= @threshold
                else
                  @count = 0
                  @opened_at = nil
                end
              end

              response
            end

            private

            def check_circuit!
              return unless @opened_at

              elapsed = Time.now - @opened_at
              if elapsed >= @reset_window
                @count     = 0
                @opened_at = nil
              else
                raise ThrottleCircuitOpenError,
                      "Graph API circuit open — throttled, retry in #{(@reset_window - elapsed).ceil}s"
              end
            end
          end
        end
      end
    end
  end
end
