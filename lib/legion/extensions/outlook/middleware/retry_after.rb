# frozen_string_literal: true

require 'faraday'

module Legion
  module Extensions
    module Outlook
      module Middleware
        # Faraday middleware: honours the Retry-After response header on HTTP 429.
        #
        # When the Graph API throttles a request it returns 429 with a Retry-After
        # header (integer seconds).  This middleware sleeps for that duration and
        # retries the request once before passing the final response downstream.
        class RetryAfter < Faraday::Middleware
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
          rescue ArgumentError
            nil
          end
        end
      end
    end
  end
end
