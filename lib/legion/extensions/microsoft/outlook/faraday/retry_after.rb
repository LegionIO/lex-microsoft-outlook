# frozen_string_literal: true

require 'faraday'

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Faraday
          # Faraday middleware: honours the Retry-After response header on HTTP 429.
          #
          # When the Graph API throttles a request it returns 429 with a Retry-After
          # header (integer seconds). This middleware sleeps for that duration and
          # retries the request once before passing the final response downstream.
          class RetryAfter < ::Faraday::Middleware
            def call(env)
              response = @app.call(env)

              if response.status == 429
                retry_after = parse_retry_after(response.headers['Retry-After'])
                if retry_after&.positive?
                  sleep(retry_after)
                  response = @app.call(env.dup)
                end
              end

              response
            end

            private

            def parse_retry_after(header_value)
              return nil if header_value.nil? || header_value.empty?

              Integer(header_value, 10)
              # rubocop:disable Legion/RescueLogging/NoCapture
              # Pure header parser with no logger in scope — an unparseable
              # Retry-After simply means "no server guidance"; the caller falls
              # back to its own policy. Logging here would be noise.
            rescue ArgumentError
              nil
              # rubocop:enable Legion/RescueLogging/NoCapture
            end
          end
        end
      end
    end
  end
end
